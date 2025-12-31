using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Follow;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Praise;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Tags;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Search.DelveApi.Utils;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Flighting;
using Newtonsoft.Json;

namespace Microsoft.Office.Server.Search.DelveApi;

internal sealed class MiddleTierApi
{
	private enum TidbitMode
	{
		FromModifiedTidbit,
		FromModifiedTrendingAndViewedTidbit,
		FromLastModifier,
		FromModifiedEdgeWithUserFallback
	}

	private static readonly Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[] EdgesBetweenNonUserNodes = new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[1] { Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TaggedWith };

	private static readonly Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[] TidbitEdgeTypes = new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[3]
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ModifiedTidbit,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingInTenant,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ViewedTidbit
	};

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory dataAccessFactory;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication userProfileApp;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.DelveAvailabilityDataSource delveAvailabilityDataSource;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchDataSource sharePointSearchDataSource;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer.YammerDataSource yammerDataSource;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IActivityTagSuggestionsDataSource activityTagSuggestionsDataSource;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IServiceFabricUtilities serviceFabricUtilities;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePointProfileProvider sharePointProfileProvider;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AzureAdGraphProvider azureAdGraphProvider;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchDataSource SharePointSearchDataSource => sharePointSearchDataSource ?? (sharePointSearchDataSource = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchDataSource(dataAccessFactory, apiContext));

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.DelveAvailabilityDataSource DelveAvailabilityDataSource => delveAvailabilityDataSource ?? (delveAvailabilityDataSource = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.DelveAvailabilityDataSource(dataAccessFactory));

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer.YammerDataSource YammerDataSource => yammerDataSource ?? (yammerDataSource = new Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer.YammerDataSource(dataAccessFactory));

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IServiceFabricUtilities ServiceFabricUtilities => serviceFabricUtilities ?? (serviceFabricUtilities = dataAccessFactory.CreateServiceFabricUtilities());

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IActivityTagSuggestionsDataSource ActivityTagSuggestionsDataSource => activityTagSuggestionsDataSource ?? (activityTagSuggestionsDataSource = dataAccessFactory.CreateActivityTagSuggestionsDataSource());

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange.IExchangeDataProvider ExchangeDataProvider => dataAccessFactory.CreateExchangeDataProvider();

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.AnalyticsSignals AnalyticsSignals => new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.AnalyticsSignals(apiContext, dataAccessFactory);

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange.OfficeGraphDataProvider OfficeGraphDataProvider => dataAccessFactory.CreateOfficeGraphDataProvider();

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IDocumentPreviewDataSource DocumentPreviewDataSource => dataAccessFactory.CreateDocumentPreviewDataSource();

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication UserProfileApp => userProfileApp ?? (userProfileApp = dataAccessFactory.CreateUserProfileApplication());

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePointProfileProvider SharePointProfileProvider => sharePointProfileProvider ?? (sharePointProfileProvider = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePointProfileProvider(dataAccessFactory.CreateSharePointHttpClient()));

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AzureAdGraphProvider AzureAdGraphProvider => azureAdGraphProvider ?? (azureAdGraphProvider = dataAccessFactory.CreateAzureAdGraphProvider());

	public MiddleTierApi(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory dataAccessFactory)
	{
		this.dataAccessFactory = dataAccessFactory;
		apiContext = dataAccessFactory.CreateDelveApiContext();
	}

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IPraiseDataSource CreatePraiseDataSource()
	{
		return dataAccessFactory.CreatePraiseDataSource();
	}

	public async Task<List<Microsoft.Office.Server.Search.DelveApi.DataModel.Board>> GetFeeds(string actorId, Microsoft.Office.Server.Search.DelveApi.BoardQueryOptions boardOptions)
	{
		ulong parsedActorId = 0uL;
		if (actorId.ToLower() != "me" && !ulong.TryParse(actorId, NumberStyles.None, CultureInfo.InvariantCulture, out parsedActorId))
		{
			string message = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.CreateValueNotValidForParameterString(actorId, "actorId");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidActorIdFormat, message);
		}
		Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions queryOptions = boardOptions.QueryOptions;
		int skip = queryOptions.Skip;
		int top = queryOptions.Top;
		string queryFilter = queryOptions.QueryFilter;
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = queryOptions.ExcludedItemTypes;
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.Board> feeds = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.Board>();
		string[] knownFeeds = Microsoft.Office.Server.Search.DelveApi.DelveConstants.KnownFeeds;
		IList<string> feedNames;
		if (string.IsNullOrEmpty(boardOptions.BoardName))
		{
			if (!queryOptions.HasNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItems))
			{
				return knownFeeds.Select((string x) => new Microsoft.Office.Server.Search.DelveApi.DataModel.Board
				{
					Name = x
				}).Skip(skip).Take(top)
					.ToList();
			}
			feedNames = knownFeeds;
		}
		else
		{
			feedNames = ValidateAndFilterFeedNames(boardOptions.BoardName, knownFeeds, Microsoft.Office.Server.Search.DelveApi.DelveConstants.InternalFeeds);
		}
		if (queryOptions.TryGetNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItems, out var boardItemsNavigationOptions))
		{
			skip = boardItemsNavigationOptions.Skip;
			top = boardItemsNavigationOptions.Top;
		}
		ValidateParameterLessThanMax(top, 100, "limit");
		Microsoft.Office.Server.Search.DelveApi.DataModel.User user = null;
		if (feedNames.Contains("modified"))
		{
			user = await SharePointSearchDataSource.GetPersonById(parsedActorId).ConfigureAwait(continueOnCapturedContext: false);
			ThrowUserNotFoundIfPersonIsNull(user);
		}
		foreach (string feedName in feedNames)
		{
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> contentItems = null;
			string[] selectProperties = queryOptions.SelectProperties;
			string feedNameOverride = null;
			TidbitMode tidbitMode = TidbitMode.FromModifiedTidbit;
			switch (feedName)
			{
			case "infeed":
			{
				bool useFallbackQuery = false;
				try
				{
					contentItems = await GetMyFeed(skip, top, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
				}
				catch (Microsoft.Office.Server.Search.DelveApi.MiddleTierMeNotInIndexException)
				{
					ULS.SendTraceTag(7201038u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "User not in index, falling back to trending in tenant query");
					useFallbackQuery = true;
				}
				if (useFallbackQuery)
				{
					contentItems = await GetTrendingInTenant(skip, top, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
					feedNameOverride = "trendingintenant";
				}
				break;
			}
			case "modified":
				contentItems = GetModified(user, skip, top, selectProperties, excludedItemTypes);
				tidbitMode = ((parsedActorId == 0) ? TidbitMode.FromLastModifier : TidbitMode.FromModifiedEdgeWithUserFallback);
				break;
			case "trending":
				contentItems = await GetTrending(parsedActorId, skip, top, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
				tidbitMode = TidbitMode.FromLastModifier;
				break;
			case "activitytags":
				contentItems = await GetDocumentsForActivityTags(boardOptions.ActivityTagIds, queryFilter, skip, top, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
				break;
			case "attachments":
				contentItems = await GetAttachmentsFeed(parsedActorId, skip, top, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
				break;
			case "federatedfeed":
				contentItems = await GetFederatedFeed(skip, 130, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
				break;
			case "favorites":
				contentItems = await GetFavoriteDocuments(skip, top, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
				break;
			}
			if (contentItems != null)
			{
				await AddExtraPropertiesToContentItems(queryOptions, contentItems, user, tidbitMode).ConfigureAwait(continueOnCapturedContext: false);
				feeds.Add(new Microsoft.Office.Server.Search.DelveApi.DataModel.Board
				{
					Name = (feedNameOverride ?? feedName),
					Items = contentItems
				});
			}
		}
		return feeds;
	}

	private Task AddExtraPropertiesToContentItems(Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions queryOptions, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> contentItems, Microsoft.Office.Server.Search.DelveApi.DataModel.User user, TidbitMode tidbitMode)
	{
		IList<Task> list = new List<Task>();
		if (queryOptions.HasNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItemTags))
		{
			int top = queryOptions.GetNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItemTags).Top;
			list.Add(AddTagsToContentItems(contentItems, top));
		}
		if (queryOptions.HasNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItemTidbit))
		{
			list.Add(AddTidbitsToContentItems(user, contentItems, tidbitMode));
		}
		if (!list.Any())
		{
			return Task.FromResult(0);
		}
		return Task.WhenAll(list.ToArray());
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.RelatedContent> GetRelatedContent(string docid, Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes)
	{
		if (!ulong.TryParse(docid, NumberStyles.None, CultureInfo.InvariantCulture, out var parsedDocId))
		{
			string message = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.CreateValueNotValidForParameterString(docid, "docid");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidDocIdFormat, message);
		}
		Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item = await GetItemById(parsedDocId).ConfigureAwait(continueOnCapturedContext: false);
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> contentItems = await SharePointSearchDataSource.GetRecommendedDocumentsAsync(item.Address, 10, null, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
		if (options.HasNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItemTidbit))
		{
			await AddTidbitsToContentItems(null, contentItems, TidbitMode.FromLastModifier).ConfigureAwait(continueOnCapturedContext: false);
		}
		return new Microsoft.Office.Server.Search.DelveApi.DataModel.RelatedContent(new Microsoft.Office.Server.Search.DelveApi.DataModel.User[0], contentItems);
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> GetEmbedDocumentRepresentation(Uri url)
	{
		Microsoft.Office.Server.Search.DelveApi.DelveEmbedProvider delveEmbedProvider = new Microsoft.Office.Server.Search.DelveApi.DelveEmbedProvider(dataAccessFactory);
		return delveEmbedProvider.GetEmbedDocumentRepresentation(url);
	}

	private static IList<string> ValidateAndFilterFeedNames(string boardName, string[] knownFeeds, string[] internalFeeds)
	{
		IEnumerable<string> inputFeeds = (from x in boardName.Split(',').Distinct()
			select x.ToLower()).ToList();
		IEnumerable<string> knownFeedsLowerCase = knownFeeds.Select((string x) => x.ToLower()).ToList();
		IEnumerable<string> internalFeedsLowerCase = internalFeeds.Select((string x) => x.ToLower()).ToList();
		IEnumerable<string> enumerable = inputFeeds.Where((string x) => !knownFeedsLowerCase.Contains(x) && !internalFeedsLowerCase.Contains(x)).ToList();
		if (enumerable.Any())
		{
			string text = string.Join(", ", enumerable);
			string message = string.Format(CultureInfo.InvariantCulture, "Unknown feed(s) specified: {0}", new object[1] { text });
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidBoardName, message);
		}
		return knownFeeds.Where((string x) => inputFeeds.Contains(x.ToLower())).Concat(internalFeeds.Where((string x) => inputFeeds.Contains(x.ToLower()))).ToList();
	}

	private async Task AddTagsToContentItems(IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> contentItems, int maxTagsPerItem)
	{
		IList<ulong> docids = contentItems.Select((Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem x) => x.DocId).ToList();
		IDictionary<ulong, IList<string>> tagsMap = await SharePointSearchDataSource.GetTagsForItems(docids).ConfigureAwait(continueOnCapturedContext: false);
		if (tagsMap == null)
		{
			return;
		}
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem contentItem in contentItems)
		{
			contentItem.Tags = (tagsMap.TryGetValue(contentItem.DocId, out var value) ? value.Take(maxTagsPerItem).ToList() : new List<string>());
		}
	}

	private async Task AddTidbitsToContentItems(Microsoft.Office.Server.Search.DelveApi.DataModel.User user, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> contentItems, TidbitMode tidbitMode)
	{
		List<ulong> actorIds = new List<ulong>();
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> unresolvedContentItems = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>();
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityData> activityDataList = (from x in contentItems.GetNonNullElements()
			select x.InternalActivityData).ToList();
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> resolvedPeople;
		if (tidbitMode != TidbitMode.FromLastModifier)
		{
			foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityData item in activityDataList)
			{
				IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge> edges = item.Edges;
				if (edges == null)
				{
					continue;
				}
				if (tidbitMode == TidbitMode.FromModifiedEdgeWithUserFallback)
				{
					actorIds.AddRange(from x in edges
						where x.ActorId != 0 && x.Action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Modified
						select x.ActorId);
				}
				else
				{
					actorIds.AddRange(from x in edges
						where x.OtherActorId != 0 && !EdgesBetweenNonUserNodes.Contains(x.Action)
						select x.OtherActorId);
				}
			}
			IList<ulong> distinctActorIds = actorIds.Distinct().ToList();
			resolvedPeople = await SharePointSearchDataSource.GetPeopleById(distinctActorIds, distinctActorIds.Count).ConfigureAwait(continueOnCapturedContext: false);
			Dictionary<ulong, Microsoft.Office.Server.Search.DelveApi.DataModel.User> peopleById = new Dictionary<ulong, Microsoft.Office.Server.Search.DelveApi.DataModel.User>(resolvedPeople.Count);
			foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.User item2 in resolvedPeople)
			{
				peopleById.Add(item2.ActorId, item2);
			}
			foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem contentItem in contentItems)
			{
				if (contentItem.ItemSource != Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemSource.Exchange)
				{
					Microsoft.Office.Server.Search.DelveApi.DataModel.Activity activity = ActivityFromTidbitEdges(contentItem.InternalActivityData, peopleById, tidbitMode);
					if (activity != null)
					{
						contentItem.Tidbit = activity;
						continue;
					}
				}
				unresolvedContentItems.Add(contentItem);
			}
		}
		else
		{
			unresolvedContentItems = contentItems;
			resolvedPeople = new Microsoft.Office.Server.Search.DelveApi.DataModel.User[0];
		}
		if (!unresolvedContentItems.Any())
		{
			return;
		}
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.User> allResolvedPeople = null;
		if (tidbitMode != TidbitMode.FromModifiedEdgeWithUserFallback)
		{
			IList<string> emails = new List<string>();
			foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item3 in unresolvedContentItems)
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityData internalActivityData = item3.InternalActivityData;
				if (!string.IsNullOrEmpty(internalActivityData.AuthorEmail))
				{
					emails.Add(internalActivityData.AuthorEmail);
				}
				if (!string.IsNullOrEmpty(internalActivityData.EditorEmail))
				{
					emails.Add(internalActivityData.EditorEmail);
				}
			}
			bool hasAttachments = contentItems.Any((Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem x) => x.ItemSource == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemSource.Exchange);
			IList<string> distinctEmails = (from x in emails.Distinct()
				where resolvedPeople.All((Microsoft.Office.Server.Search.DelveApi.DataModel.User y) => y.Email != x)
				select x).ToList();
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> peopleFromFromEmail = await SharePointSearchDataSource.GetPeopleByEmail(distinctEmails, distinctEmails.Count, hasAttachments).ConfigureAwait(continueOnCapturedContext: false);
			allResolvedPeople = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.User>(resolvedPeople);
			allResolvedPeople.AddRange(peopleFromFromEmail);
		}
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item4 in unresolvedContentItems)
		{
			bool isAttachment = item4.ItemSource == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemSource.Exchange;
			Microsoft.Office.Server.Search.DelveApi.DataModel.Activity activity2 = ActivityFromProperties(user, item4.InternalActivityData, allResolvedPeople, isAttachment, tidbitMode);
			if (activity2 != null)
			{
				item4.Tidbit = activity2;
				continue;
			}
			item4.Tidbit = new Microsoft.Office.Server.Search.DelveApi.DataModel.Activity
			{
				Type = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityType.none
			};
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User>> GetPeople(string userId, bool getUserProperties, Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options)
	{
		int limit = options.Top;
		ValidateParameterLessThanMax(limit, 100, "limit");
		if (string.IsNullOrEmpty(userId))
		{
			string message = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.CreateValueNotValidForParameterString(userId, "userId");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidActorIdFormat, message);
		}
		if (Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.IsEmail(userId))
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.User userByEmail = await GetUserByEmail(userId, options, limit).ConfigureAwait(continueOnCapturedContext: false);
			ThrowUserNotFoundIfPersonIsNull(userByEmail);
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.User[1] { userByEmail };
		}
		Guid aadObjectId = Guid.Empty;
		bool useAadObjectId = false;
		ulong parsedActorId = 0uL;
		if (Guid.TryParse(userId, out aadObjectId))
		{
			useAadObjectId = true;
		}
		else if (userId.ToLower() != "me" && !ulong.TryParse(userId, NumberStyles.None, CultureInfo.InvariantCulture, out parsedActorId))
		{
			string message2 = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.CreateValueNotValidForParameterString(userId, "userId");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidActorIdFormat, message2);
		}
		int directsLimit;
		int peersLimit;
		int workingWithLimit;
		int bothWorkWithLimit;
		int relatedPeopleLimit;
		int managersSkip;
		int directsSkip;
		int peersSkip;
		int workingWithSkip;
		int bothWorkWithSkip;
		int relatedPeopleSkip;
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties properties;
		int managersLimit = ParseUserNavigationProperties(getUserProperties, options, parsedActorId, out directsLimit, out peersLimit, out workingWithLimit, out bothWorkWithLimit, out relatedPeopleLimit, out managersSkip, out directsSkip, out peersSkip, out workingWithSkip, out bothWorkWithSkip, out relatedPeopleSkip, out properties);
		int orgQueryLimit = managersLimit + managersSkip + directsLimit + directsSkip + peersLimit + peersSkip + workingWithLimit + workingWithSkip + bothWorkWithLimit + relatedPeopleLimit + relatedPeopleSkip;
		Microsoft.Office.Server.Search.DelveApi.DataModel.User user = ((!useAadObjectId) ? (await SharePointSearchDataSource.GetPersonById(parsedActorId, properties, orgQueryLimit).ConfigureAwait(continueOnCapturedContext: false)) : (await SharePointSearchDataSource.GetPersonByAadObjectId(aadObjectId, properties, orgQueryLimit).ConfigureAwait(continueOnCapturedContext: false)));
		ThrowUserNotFoundIfPersonIsNull(user);
		user.Managers = SkipAndReduceToLimit(user.Managers, managersSkip, managersLimit);
		user.Directs = SkipAndReduceToLimit(user.Directs, directsSkip, directsLimit);
		user.Peers = SkipAndReduceToLimit(user.Peers, peersSkip, peersLimit);
		user.WorkingWith = SkipAndReduceToLimit(user.WorkingWith, workingWithSkip, workingWithLimit);
		user.CommonColleagues = SkipAndReduceToLimit(user.CommonColleagues, bothWorkWithSkip, bothWorkWithLimit);
		user.RelatedPeople = SkipAndReduceToLimit(user.RelatedPeople, relatedPeopleSkip, relatedPeopleLimit);
		return new Microsoft.Office.Server.Search.DelveApi.DataModel.User[1] { user };
	}

	private static int ParseUserNavigationProperties(bool getUserProperties, Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options, ulong parsedActorId, out int directsLimit, out int peersLimit, out int workingWithLimit, out int bothWorkWithLimit, out int relatedPeopleLimit, out int managersSkip, out int directsSkip, out int peersSkip, out int workingWithSkip, out int bothWorkWithSkip, out int relatedPeopleSkip, out Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties properties)
	{
		int top = 0;
		directsLimit = 0;
		peersLimit = 0;
		workingWithLimit = 0;
		bothWorkWithLimit = 0;
		relatedPeopleLimit = 0;
		managersSkip = 0;
		directsSkip = 0;
		peersSkip = 0;
		workingWithSkip = 0;
		bothWorkWithSkip = 0;
		relatedPeopleSkip = 0;
		properties = (getUserProperties ? Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Self : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.None);
		if (ParseUserNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserManagers, options, ref top, ref managersSkip))
		{
			properties |= Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Manager;
		}
		if (ParseUserNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserDirects, options, ref directsLimit, ref directsSkip))
		{
			properties |= Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Directs;
		}
		if (ParseUserNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserPeers, options, ref peersLimit, ref peersSkip))
		{
			properties |= Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Peers;
		}
		if (ParseUserNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserWorkingWith, options, ref workingWithLimit, ref workingWithSkip))
		{
			properties |= Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.WorkingWith;
		}
		if (ParseUserNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserCommonColleagues, options, ref bothWorkWithLimit, ref bothWorkWithSkip))
		{
			if (parsedActorId == 0)
			{
				string message = string.Format(CultureInfo.InvariantCulture, "Common colleagues is only available when actorId is not 'me'");
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.CommenColleaguesNotAvailableForGivenActorId, message);
			}
			properties |= Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.BothWorkWith;
		}
		if (ParseUserNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserRelatedPeople, options, ref relatedPeopleLimit, ref relatedPeopleSkip))
		{
			if (parsedActorId != 0)
			{
				string message2 = string.Format(CultureInfo.InvariantCulture, "People relations is only available for actorId 'me'");
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.RelatedPeopleNotAvailableForGivenActorId, message2);
			}
			properties |= Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.RelatedPeople;
		}
		return top;
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.User> GetUserByEmail(string userId, Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options, int limit)
	{
		if (options.HasNavigationProperty())
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Navigation properties are not available for actorId defined as email.");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.NavigationPropertiesNotAvailableForUserEmail, message);
		}
		Task<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser> aadLookupTask = null;
		if (!apiContext.ClientPlatform.IsWebClient())
		{
			aadLookupTask = AzureAdGraphProvider.GetUserProfileByAnyEmailAsync(userId);
		}
		Microsoft.Office.Server.Search.DelveApi.DataModel.User userByEmail = (await SharePointSearchDataSource.GetPeopleByEmail(new List<string> { userId }, limit).ConfigureAwait(continueOnCapturedContext: false)).FirstOrDefault();
		if (aadLookupTask != null)
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser aadUser;
			try
			{
				aadLookupTask.Wait();
				aadUser = aadLookupTask.Result;
			}
			catch (AggregateException ex)
			{
				aadUser = null;
				ULS.SendTraceTag(8714328u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to look up e-mail {0} in AAD: {1}", userId, ex.InnerException);
			}
			if (aadUser != null && aadUser.ProxyAddresses.Any())
			{
				if (userByEmail == null && string.Compare(aadUser.UserPrincipalName, userId, StringComparison.OrdinalIgnoreCase) != 0)
				{
					userByEmail = (await SharePointSearchDataSource.GetPeopleByEmail(new List<string> { aadUser.UserPrincipalName }, limit).ConfigureAwait(continueOnCapturedContext: false)).FirstOrDefault();
				}
				if (userByEmail != null)
				{
					foreach (string item in aadUser.ProxyAddresses.Where((string x) => x.StartsWith("smtp:")))
					{
						if (string.Compare(item, userByEmail.Email, StringComparison.OrdinalIgnoreCase) != 0)
						{
							userByEmail.AddExtraEmail(item.Substring(5));
						}
					}
				}
			}
		}
		return userByEmail;
	}

	private static bool ParseUserNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty navigationProperty, Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options, ref int top, ref int skip)
	{
		if (options.TryGetNavigationProperty(navigationProperty, out var navigationOptions))
		{
			top = navigationOptions.Top;
			skip = navigationOptions.Skip;
			return true;
		}
		return false;
	}

	public async Task ExpandRecentActivity(IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> users, Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions.MiddleTierNavigationOptions options, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes)
	{
		Dictionary<ulong, Microsoft.Office.Server.Search.DelveApi.DataModel.UserActivity> activityMap = new Dictionary<ulong, Microsoft.Office.Server.Search.DelveApi.DataModel.UserActivity>();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.User user in users)
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.UserActivity userActivity = new Microsoft.Office.Server.Search.DelveApi.DataModel.UserActivity();
			userActivity.RecentlyModified = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>();
			Microsoft.Office.Server.Search.DelveApi.DataModel.UserActivity userActivity2 = userActivity;
			ulong actorId = user.ActorId;
			Microsoft.Office.Server.Search.DelveApi.DataModel.UserActivity value = (user.RecentActivity = userActivity2);
			activityMap[actorId] = value;
		}
		int maxItemsPerUser = options.Top;
		int contentItemsToFetch = activityMap.Count * maxItemsPerUser * 4;
		contentItemsToFetch = Math.Min(contentItemsToFetch, 400);
		List<ulong> actorIds = users.Select((Microsoft.Office.Server.Search.DelveApi.DataModel.User x) => x.ActorId).ToList();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item in await SharePointSearchDataSource.GetRecentlyModifiedBy(actorIds, 0, contentItemsToFetch, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false))
		{
			if (item.InternalActivityData != null && item.InternalActivityData.Edges != null)
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge activityDataEdge = item.InternalActivityData.Edges.FirstOrDefault((Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge x) => x.Action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Modified);
				if (activityDataEdge != null && activityMap.TryGetValue(activityDataEdge.ActorId, out var value2) && value2.RecentlyModified.Count < maxItemsPerUser)
				{
					value2.RecentlyModified.Add(item);
				}
			}
		}
	}

	private static void ThrowUserNotFoundIfPersonIsNull(Microsoft.Office.Server.Search.DelveApi.DataModel.User user)
	{
		if (user == null)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierNotFoundException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UserNotFound, "User not found");
		}
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.User>> GetPeopleByPartialName(string queryText, int limit, int offset, int lcid, params string[] excludeIds)
	{
		ValidateParameterGreaterOrEqualToZero(offset, "offset");
		ValidateParameterGreaterOrEqualToZero(limit, "limit");
		return SharePointSearchDataSource.GetPeopleByPartialName(queryText, limit, offset, lcid, excludeIds);
	}

	public Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ActivityTagSuggestion>> GetActivityTagSuggestions(string queryText, int limit)
	{
		ValidateParameterGreaterOrEqualToZero(limit, "limit");
		return ActivityTagSuggestionsDataSource.GetActivityTagSuggestions(queryText, limit, "Tag,PersonalizedTag");
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetDocumentsByQueryText(string queryText, Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options, int lcid)
	{
		ValidateParameterGreaterOrEqualToZero(options.Skip, "offset");
		ValidateParameterGreaterOrEqualToZero(options.Top, "limit");
		Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> results = await SharePointSearchDataSource.GetDocumentsByQueryText(queryText, options, lcid).ConfigureAwait(continueOnCapturedContext: false);
		await AddExtraPropertiesToContentItems(options, results.Results, null, TidbitMode.FromModifiedTidbit).ConfigureAwait(continueOnCapturedContext: false);
		return results;
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag>> GetActivityTagsByQueryText(string queryText, int limit)
	{
		ValidateParameterGreaterOrEqualToZero(limit, "limit");
		return SharePointSearchDataSource.GetActivityTagsByQueryText(queryText, limit);
	}

	public Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag>> GetFollowedActivityTags(int limit)
	{
		return SharePointSearchDataSource.GetFollowedActivityTags(limit);
	}

	public Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetFavoriteDocuments(int skip, int limit, string[] selectProperties, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes)
	{
		ValidateParameterGreaterOrEqualToZero(skip, "offset");
		ValidateParameterGreaterOrEqualToZero(limit, "limit");
		return SharePointSearchDataSource.GetFavoriteDocuments(skip, limit, selectProperties, excludedItemTypes);
	}

	private async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetMyFeed(int skip, int limit, string[] selectProperties, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes)
	{
		if (apiContext.FlightConfiguration.IsFlightEnabled(ExpFeatureId.DelveApiFeedManager))
		{
			return await GetFederatedFeed(skip, limit, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
		}
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-HomeFeed", TaggingUtilities.ReserveTag(8714329u), TaggingUtilities.ReserveTag(8714330u), TaggingUtilities.ReserveTag(8714331u));
		int num = default(int);
		_ = num;
		_ = 1;
		try
		{
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> myFeedResults = await SharePointSearchDataSource.GetMyFeed(skip, limit, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return myFeedResults;
		}
		catch (Microsoft.Office.Server.Search.DelveApi.MiddleTierMeNotInIndexException)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(8714332u), "User not in index, falling back to trending in tenant query");
			throw;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8714333u), TaggingUtilities.ReserveTag(8714334u));
			throw;
		}
	}

	private async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetTrendingInTenant(int skip, int limit, string[] selectProperties, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-TrendingInTenantFeed", TaggingUtilities.ReserveTag(8714335u), TaggingUtilities.ReserveTag(8714336u), TaggingUtilities.ReserveTag(8714337u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> trendingInTenantResults = await SharePointSearchDataSource.GetTrendingInTenant(skip, limit, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return trendingInTenantResults;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8714338u), TaggingUtilities.ReserveTag(8714339u));
			throw;
		}
	}

	private IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> GetModified(Microsoft.Office.Server.Search.DelveApi.DataModel.User user, int skip, int limit, string[] selectProperties, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveApi-Request-ModifiedFeed", TaggingUtilities.ReserveTag(8714368u), TaggingUtilities.ReserveTag(8714369u), TaggingUtilities.ReserveTag(8714370u));
		try
		{
			ThrowUserNotFoundIfPersonIsNull(user);
			ulong actorId = (user.IsMe ? 0 : user.ActorId);
			bool runInSeparateThread = !apiContext.NoQueryThreadsOverride;
			Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> modifiedContent = SharePointSearchDataSource.GetModifiedContent(actorId, skip, limit, selectProperties, excludedItemTypes, runInSeparateThread);
			Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> contentModifiedBy = SharePointSearchDataSource.GetContentModifiedBy(user, skip, limit, selectProperties, excludedItemTypes, runInSeparateThread);
			Task.WhenAll<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>>(modifiedContent, contentModifiedBy).WaitAndUnwrapException();
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> result = modifiedContent.Result;
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> result2 = contentModifiedBy.Result;
			IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> source = result.Union(result2, new Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.ContentItemByIdComparer());
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> result3 = source.OrderByDescending((Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem document) => document, new Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.ContentItemByLastModifiedComparer()).Take(limit).ToList();
			sPReliabilityMonitor.Success();
			return result3;
		}
		catch (Exception e)
		{
			sPReliabilityMonitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8714371u), TaggingUtilities.ReserveTag(8714372u));
			throw;
		}
	}

	private async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetTrending(ulong actorId, int skip, int limit, string[] selectProperties, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-TrendingAroundPersonFeed", TaggingUtilities.ReserveTag(8714373u), TaggingUtilities.ReserveTag(8714374u), TaggingUtilities.ReserveTag(8714375u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> trendingAroundPersonTask = await SharePointSearchDataSource.GetTrendingContent(actorId, skip, limit, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return trendingAroundPersonTask;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8714376u), TaggingUtilities.ReserveTag(8714377u));
			throw;
		}
	}

	private async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetDocumentsForActivityTags(List<ulong> activityTagIds, string queryFilter, int skip, int limit, string[] selectProperties, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes)
	{
		return await SharePointSearchDataSource.GetDocumentsForActivityTags(activityTagIds, queryFilter, skip, limit, selectProperties, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
	}

	private Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetAttachmentsFeed(ulong actorId, int skip, int limit, string[] selectProperties, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes)
	{
		return SharePointSearchDataSource.GetAttachmentsFeed(actorId, skip, limit, selectProperties, excludedItemTypes);
	}

	private Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetFederatedFeed(int skip, int limit, string[] selectProperties, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes)
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SearchResultsFederator searchResultsFederator = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SearchResultsFederator(SharePointSearchDataSource);
		return searchResultsFederator.GetFederatedFeed(skip, limit, selectProperties, excludedItemTypes);
	}

	public async Task<bool> LikeItem(ulong docId)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item = await GetItemById(docId).ConfigureAwait(continueOnCapturedContext: false);
		return await AnalyticsSignals.LikeItem(null, item.Address).ConfigureAwait(continueOnCapturedContext: false);
	}

	public async Task<bool> UnLikeItem(ulong docId)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item = await GetItemById(docId).ConfigureAwait(continueOnCapturedContext: false);
		return await AnalyticsSignals.UnLikeItem(null, item.Address).ConfigureAwait(continueOnCapturedContext: false);
	}

	public async Task<bool> TagItem(ulong docId, string tagTitle)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item = await GetItemById(docId).ConfigureAwait(continueOnCapturedContext: false);
		return await AnalyticsSignals.TagItem(null, item.Address, tagTitle).ConfigureAwait(continueOnCapturedContext: false);
	}

	public async Task<bool> UnTagItem(ulong docId, string tagTitle)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item = await GetItemById(docId).ConfigureAwait(continueOnCapturedContext: false);
		return await AnalyticsSignals.UnTagItem(null, item.Address, tagTitle).ConfigureAwait(continueOnCapturedContext: false);
	}

	public async Task<List<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ContentItemActivityTags>> GetActivityTagsForDocuments(List<ulong> documentIds)
	{
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge> tagEdges = await SharePointSearchDataSource.GetTagsAsEdgesForItems(documentIds).ConfigureAwait(continueOnCapturedContext: false);
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ContentItemActivityTags> tags = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ContentItemActivityTags>();
		if (tagEdges != null)
		{
			tags = (from edge in tagEdges
				group edge by edge.ActorId into @group
				select new Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ContentItemActivityTags
				{
					DocumentId = @group.Key,
					ActivityTags = (from edge in @group
						select new Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag
						{
							Id = edge.ObjectId,
							Title = ParseTagTitle(edge.Properties.BlobContent),
							Weight = edge.Properties.Weight
						} into tag
						where !string.IsNullOrEmpty(tag.Title)
						select tag).ToList()
				}).ToList();
		}
		return tags;
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag> GetActivityTagByTitle(string title, bool onlyFollowed)
	{
		return SharePointSearchDataSource.GetActivityTagByTitle(title, onlyFollowed);
	}

	private string ParseTagTitle(string blobContent)
	{
		if (!string.IsNullOrEmpty(blobContent))
		{
			Dictionary<string, string> dictionary = JsonConvert.DeserializeObject<Dictionary<string, string>>(blobContent);
			if (dictionary != null && dictionary.ContainsKey("TagName"))
			{
				return dictionary["TagName"];
			}
			ULS.SendTraceTag(8209221u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "There is no tag name in blob content.");
		}
		return null;
	}

	public Task<bool> SendSignals(RequestSignal[] requestSignals)
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.SignalValidator.Validate(requestSignals);
		return AnalyticsSignals.SendSignals(requestSignals);
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.UserServiceAvailability> GetDelveAvailabilityStatus()
	{
		return new Microsoft.Office.Server.Search.DelveApi.DataModel.UserServiceAvailability(await DelveAvailabilityDataSource.GetDelveAvailability().ConfigureAwait(continueOnCapturedContext: false));
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.ModernGroup> GetModernGroupInfo(Guid groupId)
	{
		return new Microsoft.Office.Server.Search.DelveApi.DataModel.ModernGroup(await AzureAdGraphProvider.GetGroupInfoByIdAsync(groupId).ConfigureAwait(continueOnCapturedContext: false));
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ModernGroup>> GetAllUserGroups(Guid userId)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphGroup[] aadGroups = await AzureAdGraphProvider.GetAllUserGroups(userId).ConfigureAwait(continueOnCapturedContext: false);
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ModernGroup> modernGroups = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ModernGroup>();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphGroup item2 in aadGroups.Where((Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphGroup aad) => aad.GroupType == "Unified"))
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.ModernGroup item = new Microsoft.Office.Server.Search.DelveApi.DataModel.ModernGroup(item2);
			modernGroups.Add(item);
		}
		return modernGroups;
	}

	public Task<bool> IsUserGroupMember(Guid groupId, Guid userId)
	{
		return AzureAdGraphProvider.IsUserGroupMember(groupId, userId);
	}

	public Task<bool> IsUserGroupOwner(Guid groupId, Guid userId)
	{
		return AzureAdGraphProvider.IsUserGroupOwner(groupId, userId);
	}

	public Task<bool> AddUserToGroup(Guid groupId, Guid userId)
	{
		return AzureAdGraphProvider.AddUserToGroup(groupId, userId);
	}

	public Task<bool> RemoveUserFromGroup(Guid groupId, Guid userId)
	{
		return AzureAdGraphProvider.RemoveUserFromGroup(groupId, userId);
	}

	public Guid GetSiteSubscriptionId()
	{
		return ServiceFabricUtilities.CurrentTenantId;
	}

	public Task<bool> SetUserProfileSettings(int flag, bool flagValue)
	{
		return UserProfileApp.SetDelveSettingsFlag(flag, flagValue);
	}

	public Task<bool> GetUserProfileSettings(int flag)
	{
		return UserProfileApp.GetDelveSettingsFlag(flag);
	}

	public Task<bool> GetOfficeGraphEnabled()
	{
		return UserProfileApp.GetOfficeGraphEnabled();
	}

	public Task<int> SetOfficeGraphEnabled(bool enabled)
	{
		return UserProfileApp.SetOfficeGraphEnabled(enabled);
	}

	public Task<bool> AddToPersonMru(string name, string email)
	{
		return UserProfileApp.AddToPersonMru(name, email);
	}

	public Task<bool> SetDelveSettingsFlags(int flags)
	{
		return UserProfileApp.SetDelveSettingsFlags(flags);
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer.YammerCommentCountResponse> GetYammerCommentCounts(IList<string> urls)
	{
		return YammerDataSource.GetYammerCommentCounts(urls);
	}

	public Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.DelveAttachment GetExchangeAttachmentById(string attachmentId)
	{
		return ExchangeDataProvider.GetAttachmentById(attachmentId);
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem[]> GetPraiseAsync(string userName, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection direction, DateTime? startDate, DateTime? endDate)
	{
		using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IPraiseDataSource praiseDataSource = CreatePraiseDataSource();
		return praiseDataSource.GetPraiseAsync(userName, direction, startDate, endDate);
	}

	public Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem PostPraise(string userName, int? badgeId, string message, bool? skipEmailNotification)
	{
		using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IPraiseDataSource praiseDataSource = CreatePraiseDataSource();
		return praiseDataSource.PostPraise(userName, badgeId, message, skipEmailNotification);
	}

	public Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem SetPraiseLikeUnlike(Guid praiseId, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseLikeChange like)
	{
		using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IPraiseDataSource praiseDataSource = CreatePraiseDataSource();
		return praiseDataSource.SetPraiseLikeUnlike(praiseId, like);
	}

	public Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetDocuments(List<ulong> documentIds, string[] selectProperties)
	{
		return SharePointSearchDataSource.GetDocumentsByIds(documentIds, selectProperties);
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Follow.FollowItem> SetDocumentFollowActions(Guid webId, Guid siteId, Guid docLibId, Guid fileId, bool isFollow)
	{
		string resourceId = Microsoft.Office.Server.Search.DelveApi.Utils.GraphResourceIdHelper.GetResourceId(webId, siteId, docLibId, fileId);
		return OfficeGraphDataProvider.SetDocumentFollowActions(resourceId, "Delve", apiContext.ClientPlatform.ToString(), isFollow);
	}

	public Task<HttpResponseMessage> GetPreviewAsync(string siteId, string webId, string uniqueId, string docId, string token, string listItemId, string index, string resolution)
	{
		if (listItemId != null)
		{
			return ExchangeDataProvider.GetPreviewAsync(listItemId);
		}
		Guid guid = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.ParseGuidParameterOrThrowBadRequest(siteId, "siteId");
		Guid guid2 = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.ParseGuidParameterOrThrowBadRequest(webId, "webId");
		Guid guid3 = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.ParseGuidParameterOrThrowBadRequest(uniqueId, "uniqueId");
		if (token == null)
		{
			token = string.Empty;
		}
		ulong result;
		if (docId == null)
		{
			docId = string.Empty;
		}
		else if (!ulong.TryParse(docId, NumberStyles.None, CultureInfo.InvariantCulture, out result))
		{
			string message = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.CreateValueNotValidForParameterString(result, "docId");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidDocIdFormat, message);
		}
		uint result2;
		if (string.IsNullOrEmpty(index))
		{
			result2 = 0u;
		}
		else if (!uint.TryParse(index, NumberStyles.None, CultureInfo.InvariantCulture, out result2))
		{
			string message2 = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.CreateValueNotValidForParameterString(result2, "index");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidDocIdFormat, message2);
		}
		ULS.SendTraceTag(8714378u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Requested document preview for Doc ID={0}", docId);
		return DocumentPreviewDataSource.GetPreviewAsync(guid.ToString(), guid2.ToString(), guid3.ToString(), docId, token, result2, resolution);
	}

	public bool RegisterDevice(DeviceRegistrationData deviceData)
	{
		if (deviceData.Platform == null)
		{
			deviceData.Platform = string.Empty;
		}
		if (deviceData.ActivityId == null)
		{
			deviceData.ActivityId = string.Empty;
		}
		if (deviceData.DeviceToken != null && deviceData.AppId != null && deviceData.DeviceId != null)
		{
			ULS.SendTraceTag(8714379u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Requested registration for device. platform: {0}, activityId: {1}", deviceData.Platform, deviceData.ActivityId);
			return ExchangeDataProvider.RegisterDevice(deviceData);
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "Parameters cannot be null. deviceId: {0}, appId: {1}, azureTag: {2}", deviceData.DeviceToken, deviceData.AppId, deviceData.DeviceId);
	}

	public Task<HttpResponseMessage> GetPersonProfileImage(string token)
	{
		string[] array;
		try
		{
			string text = WebUtility.UrlDecode(Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.Base64DecodeAndDecompressString(token));
			array = text.Split('|');
		}
		catch (Exception)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ProfileImageInvalidToken, "Invalid profile image token specified.");
		}
		if (array.Length == 2)
		{
			if (string.Equals(array[0], "exo", StringComparison.InvariantCultureIgnoreCase))
			{
				return ExchangeDataProvider.GetPersonProfileImage(array[1]);
			}
			if (string.Equals(array[0], "spo", StringComparison.InvariantCultureIgnoreCase))
			{
				return SharePointProfileProvider.GetPersonProfileImage(array[1]);
			}
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ProfileImageInvalidToken, "Invalid profile image token specified.");
	}

	public Task<bool> GetHasLegacyBlog(string oneDriveUrl)
	{
		return SharePointProfileProvider.GetHasLegacyBlog(oneDriveUrl);
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> GetItemById(ulong docId)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item = await SharePointSearchDataSource.GetDocumentById(docId).ConfigureAwait(continueOnCapturedContext: false);
		if (item == null)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierNotFoundException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ItemNotFound, "Item not found.");
		}
		return item;
	}

	private static Microsoft.Office.Server.Search.DelveApi.DataModel.Activity ActivityFromTidbitEdges(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityData activityData, Dictionary<ulong, Microsoft.Office.Server.Search.DelveApi.DataModel.User> peopleById, TidbitMode tidbitMode)
	{
		int num = -1;
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge activityDataEdge = null;
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge> edges = activityData.Edges;
		if (edges != null)
		{
			if (tidbitMode == TidbitMode.FromModifiedTrendingAndViewedTidbit)
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[] tidbitEdgeTypes = TidbitEdgeTypes;
				foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType edgeType in tidbitEdgeTypes)
				{
					Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType type = edgeType;
					Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge activityDataEdge2 = edges.FirstOrDefault((Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge x) => x.Action == type);
					if (activityDataEdge2 != null && activityDataEdge2.Weight > num && (activityDataEdge2.Action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ViewedTidbit || peopleById.ContainsKey(activityDataEdge2.OtherActorId)))
					{
						num = activityDataEdge2.Weight;
						activityDataEdge = activityDataEdge2;
					}
				}
			}
			else
			{
				activityDataEdge = ((tidbitMode == TidbitMode.FromModifiedEdgeWithUserFallback) ? edges.FirstOrDefault((Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge x) => x.Action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Modified) : edges.FirstOrDefault((Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityDataEdge x) => x.Action == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ModifiedTidbit));
			}
		}
		if (activityDataEdge == null)
		{
			return null;
		}
		Microsoft.Office.Server.Search.DelveApi.DataModel.Activity activity = new Microsoft.Office.Server.Search.DelveApi.DataModel.Activity();
		activity.Timestamp = activityDataEdge.Time.ToUniversalTime();
		Microsoft.Office.Server.Search.DelveApi.DataModel.Activity activity2 = activity;
		switch (activityDataEdge.Action)
		{
		case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ModifiedTidbit:
			if (peopleById.ContainsKey(activityDataEdge.OtherActorId))
			{
				activity2.Type = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityType.modified;
				activity2.User = peopleById[activityDataEdge.OtherActorId];
			}
			else
			{
				ULS.SendTraceTag(7608514u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Could not create tidbit, actor ID {0} from modified tidbit edge was not found in index", activityDataEdge.OtherActorId);
				activity2 = null;
			}
			break;
		case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingInTenant:
			activity2.Type = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityType.trendingInTenant;
			break;
		case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ViewedTidbit:
			activity2.Type = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityType.viewed;
			activity2.Count = activityDataEdge.ViewCount;
			break;
		case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Modified:
			if (peopleById.ContainsKey(activityDataEdge.ActorId))
			{
				activity2.Type = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityType.modified;
				activity2.User = peopleById[activityDataEdge.ActorId];
			}
			else
			{
				ULS.SendTraceTag(7608515u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Could not create tidbit, actor ID {0} from modified edge was not found in index", activityDataEdge.ActorId);
				activity2 = null;
			}
			break;
		default:
			activity2 = null;
			break;
		}
		return activity2;
	}

	public Task<object> GetDelveProfileData(string userId, Microsoft.Office.Server.Search.DelveApi.ProfileDataQueryOptions options)
	{
		return UserProfileApp.GetDelveProfileData(userId, options);
	}

	private static Microsoft.Office.Server.Search.DelveApi.DataModel.Activity ActivityFromProperties(Microsoft.Office.Server.Search.DelveApi.DataModel.User user, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityData activityData, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> people, bool isAttachment, TidbitMode tidbitMode)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.User user2 = null;
		DateTimeOffset timestamp;
		if (tidbitMode == TidbitMode.FromModifiedEdgeWithUserFallback)
		{
			if (user == null)
			{
				return null;
			}
			timestamp = activityData.Created;
			user2 = user;
		}
		else if (isAttachment)
		{
			string authorEmail = activityData.AuthorEmail;
			string authorName = activityData.AuthorName;
			timestamp = activityData.LastModified;
			if (!string.IsNullOrEmpty(authorEmail))
			{
				user2 = people.FirstOrDefault((Microsoft.Office.Server.Search.DelveApi.DataModel.User x) => x.Email.ToUpper() == authorEmail) ?? people.FirstOrDefault((Microsoft.Office.Server.Search.DelveApi.DataModel.User x) => x.WorkEmail != null && x.WorkEmail.ToUpper() == authorEmail);
				if (user2 == null && !string.IsNullOrEmpty(authorName))
				{
					Microsoft.Office.Server.Search.DelveApi.DataModel.User user3 = new Microsoft.Office.Server.Search.DelveApi.DataModel.User();
					user3.FullName = authorName;
					user3.Email = authorEmail.ToLower();
					user2 = user3;
				}
			}
			if (user2 == null)
			{
				return null;
			}
		}
		else
		{
			string authorEmail2 = activityData.AuthorEmail;
			string editorEmail = activityData.EditorEmail;
			if ((string.IsNullOrEmpty(editorEmail) || (user2 = people.FirstOrDefault((Microsoft.Office.Server.Search.DelveApi.DataModel.User x) => x.Email.ToUpper() == editorEmail)) == null) && (string.IsNullOrEmpty(authorEmail2) || (user2 = people.FirstOrDefault((Microsoft.Office.Server.Search.DelveApi.DataModel.User x) => x.Email.ToUpper() == authorEmail2)) == null))
			{
				return null;
			}
			timestamp = activityData.LastModified;
		}
		Microsoft.Office.Server.Search.DelveApi.DataModel.Activity activity = new Microsoft.Office.Server.Search.DelveApi.DataModel.Activity();
		activity.Timestamp = timestamp;
		activity.Type = ((!isAttachment) ? Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityType.modified : Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityType.sent);
		activity.User = user2;
		return activity;
	}

	private static void ValidateParameterGreaterOrEqualToZero(int value, string parameterName)
	{
		if (value < 0)
		{
			string message = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.CreateValueNotValidForParameterString(value, parameterName);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, message);
		}
	}

	private static void ValidateParameterLessThanMax(int value, int maxValue, string parameterName)
	{
		if (value > maxValue)
		{
			string message = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.CreateValueNotValidForParameterString(value, parameterName);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, message);
		}
	}

	private static IList<T> SkipAndReduceToLimit<T>(IList<T> list, int skip, int top)
	{
		if (list == null)
		{
			return null;
		}
		if (skip > 0)
		{
			if (top > 0)
			{
				return list.Skip(skip).Take(top).ToList();
			}
			return list.Skip(skip).ToList();
		}
		if (list.Count <= top)
		{
			return list;
		}
		return list.Take(top).ToList();
	}
}
