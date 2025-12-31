using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Tags;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Search.DelveApi.Utils;
using Microsoft.SharePoint.Flighting;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal class SharePointSearchDataSource
{
	private const string RecommendedSearchSourceId = "b63ad0fd-3ab4-490d-b556-379dc4a52422";

	private const string PeoplePageDocumentsGraphQuery = "AND(actor({0},OR(action:{1},action:{2})),OR(actor({0},OR(action:{1},action:{2})),actor({3},OR(action:{4},action:{5},action:{6},action:{7}))))";

	private const string PeoplePageDocumentsGraphRankingModel = "{{\"features\":[{{\"action\":{0},\"weight\":20000,\"function\":\"timedecay(118)\"}},{{\"action\":{0},\"weight\":12000,\"function\":\"timedecay(24)\"}},{{\"action\":{1},\"weight\":1,\"function\":\"edgeweight\"}},{{\"action\":{2},\"weight\":10000,\"function\":\"timedecay(118)\"}}],\"featureCombination\":\"sum\",\"actorCombination\":\"sum\"}}";

	private const string LastModifiedTimePropertyName = "LastModifiedTime";

	private const string EventRatePropertyName = "EventRate";

	private const string ViewsLifetimeUniqueUsersPropertyName = "ViewsLifetimeUniqueUsers";

	private const string TagsGraphRankingModelTemplate = "action:{0},weight:{1},edgeFunc:time,mergeFunc:max";

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.ISharePointSearchQueryExecutor queryExecutor;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory dataAccessFactory;

	private static readonly Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[] DocumentEdgeTypes = new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[9]
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Modified,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.RecentlyViewed,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingAround,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Liked,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.LikedTidbit,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ModifiedTidbit,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ViewedTidbit,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TaggedWith,
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ActivityTagFollow
	};

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext delveApiContext;

	public SharePointSearchDataSource(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory factory, Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext delveApiContext)
	{
		dataAccessFactory = factory;
		this.delveApiContext = delveApiContext;
		Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient = dataAccessFactory.CreateSharePointHttpClient();
		queryExecutor = dataAccessFactory.CreateQueryExecutor(httpClient);
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetMyFeed(int skip, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386376u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetMyFeed start.");
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[] myFeedDocumentEdgeTypes;
			if (delveApiContext.FlightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebBoardsTidbits))
			{
				List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType>(DocumentEdgeTypes);
				list.Add(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.HomeFeedAddedToBoardTidbit);
				myFeedDocumentEdgeTypes = list.ToArray();
			}
			else
			{
				myFeedDocumentEdgeTypes = DocumentEdgeTypes;
			}
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.SetMeGraphQueryFromEdges(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.InFeed, myFeedDocumentEdgeTypes);
			query.SetGraphQueryRankingModelFromEdge(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.InFeed, "weight");
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(7386377u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetMyFeed end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetContentSharedWith(Microsoft.Office.Server.Search.DelveApi.DataModel.User user, int skip, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386378u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetContentSharedWith({0}) start.", user.ActorId);
			string alias = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.GetAlias(user.Email);
			string queryText = string.Format(CultureInfo.InvariantCulture, "SharedWithUsersOwsUser:|{0}@ AND ContentType:Document", new object[1] { alias });
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(queryText, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.SortList.Add("LastModifiedTime", Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SortDirection.Descending);
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(7386379u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetContentSharedWith end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetLikedContent(int skip, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386380u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetLikedContent start.");
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.SetMeGraphQueryFromEdges(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Liked, DocumentEdgeTypes);
			query.SetGraphQueryRankingModelFromEdge(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Liked, "time");
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(7386381u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetLikedContent end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetModifiedContent(ulong actorId, int skip, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null, bool runInSeparateThread = false)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386382u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetModifiedContent({0}) start.", actorId);
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.RunInSeparateThread = runInSeparateThread;
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.SetGraphQueryFromEdgeWithTidbits(actorId, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Modified);
			query.SetGraphQueryRankingModelFromEdge(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Modified, "time");
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			query.SortList.Add("LastModifiedTime", Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SortDirection.Descending);
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(7386383u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetModifiedContent end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetContentModifiedBy(Microsoft.Office.Server.Search.DelveApi.DataModel.User user, int skip, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null, bool runInSeparateThread = false)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386384u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetContentModifiedBy({0}) start.", user.ActorId);
			string queryText = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.GetDocumentsByAuthorEmailsQueryText(user.Email);
			if (string.IsNullOrEmpty(queryText))
			{
				throw new ArgumentException("Null or empty e-mail query");
			}
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(queryText, limit, 0, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.RunInSeparateThread = runInSeparateThread;
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.SortList.Add("LastModifiedTime", Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SortDirection.Descending);
			query.SetFavoriteEdgeGraphQuery();
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(7386385u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetContentModifiedBy end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetAttachmentsFeed(ulong actorId, int skip, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(8402514u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetAttachmentsFeed({0}) start.", actorId);
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.SetGraphQueryFromEdgeWithTidbits(actorId, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Attachments);
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(8402515u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetAttachmentsFeed end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetFederatedFeedItems(int skip = 0, int limit = 130, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(8402516u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetFederatedFeedItems start.");
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.SetMeGraphQueryFromEdges(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingAround, new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[2]
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Attachments,
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.PopularAndDistant
			}, "or");
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(8402517u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetFederatedFeedItems end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetTrendingContent(ulong actorId, int skip, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386386u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetTrendingContent({0}) start.", actorId);
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.SetGraphQueryFromEdgeWithTidbits(actorId, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingAround);
			query.SetGraphQueryRankingModelFromEdge(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingAround, "weight");
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(7386387u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetTrendingContent end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetRelatedContent(ulong actorId, int skip, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386388u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetRelatedContent({0}) start.", actorId);
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			string actorIdString = ((actorId != 0) ? actorId.ToString(CultureInfo.InvariantCulture) : "me");
			query.SetGraphQuery(string.Format(CultureInfo.InvariantCulture, "AND(actor({0},OR(action:{1},action:{2})),OR(actor({0},OR(action:{1},action:{2})),actor({3},OR(action:{4},action:{5},action:{6},action:{7}))))", actorIdString, 1020, 1003, "me", 1001, 1039, 1036, 1037));
			query.SetGraphRankingModel(string.Format(CultureInfo.InvariantCulture, "{{\"features\":[{{\"action\":{0},\"weight\":20000,\"function\":\"timedecay(118)\"}},{{\"action\":{0},\"weight\":12000,\"function\":\"timedecay(24)\"}},{{\"action\":{1},\"weight\":1,\"function\":\"edgeweight\"}},{{\"action\":{2},\"weight\":10000,\"function\":\"timedecay(118)\"}}],\"featureCombination\":\"sum\",\"actorCombination\":\"sum\"}}", new object[3] { 1003, 1020, 1001 }));
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(7386389u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetRelatedContent end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetRecentlyModifiedBy(IList<ulong> actorIds, int skip, int limit = 10, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386393u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetRecentlyModifiedBy({0}) start.", string.Join(",", actorIds));
			if (!actorIds.Any())
			{
				return new Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem[0];
			}
			string graphQuery;
			if (actorIds.Count == 1)
			{
				graphQuery = string.Format(CultureInfo.InvariantCulture, "actor({0},action:{1})", new object[2]
				{
					actorIds.First(),
					1003
				});
			}
			else
			{
				StringBuilder stringBuilder = new StringBuilder("or(");
				foreach (ulong actorId in actorIds)
				{
					if (stringBuilder.Length > 3)
					{
						stringBuilder.Append(",");
					}
					stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "actor({0},action:{1})", new object[2] { actorId, 1003 });
				}
				stringBuilder.Append(")");
				graphQuery = stringBuilder.ToString();
			}
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			string[] defaultSelectPropertiesOverride = new string[7] { "Title", "Path", "ContentClass", "ContentTypeId", "FileExtension", "SecondaryFileExtension", "FileType" };
			query.SetSelectProperties(includeDefaultSelectProperties: true, null, defaultSelectPropertiesOverride);
			query.SetGraphQuery(graphQuery);
			query.SetGraphQueryRankingModelFromEdge(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Modified, "time");
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			query.SortList.Add("LastModifiedTime", Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SortDirection.Descending);
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(7386394u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetRecentlyModifiedBy end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetTrendingInTenant(int skip, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386395u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetTrendingInTenant start.");
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.SortList.Add("EventRate", Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SortDirection.Descending);
			query.SortList.Add("ViewsLifetimeUniqueUsers", Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SortDirection.Descending);
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(7386396u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetTrendingInTenant end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetDocumentsForActivityTags(List<ulong> activityTagIds, string queryFilter, int skip, int limit = 50, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(8402518u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetDocumentsForActivityTags start.");
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(queryFilter, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			if (activityTagIds.Count == 1)
			{
				query.SetGraphQuery(string.Format(CultureInfo.InvariantCulture, "or(actor({0},action:{1}),and(actor({0},action:{1}),actor(me,action:{2})))", new object[3]
				{
					activityTagIds[0],
					1045,
					1050
				}));
			}
			else
			{
				string text = string.Format(CultureInfo.InvariantCulture, "or(");
				StringBuilder stringBuilder = new StringBuilder("or(");
				foreach (ulong activityTagId in activityTagIds)
				{
					stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "actor({0},action:{1}),", new object[2] { activityTagId, 1045 });
				}
				if (1 <= stringBuilder.Length)
				{
					stringBuilder.Length--;
				}
				object obj = text;
				text = string.Concat(obj, stringBuilder, string.Format(CultureInfo.InvariantCulture, "),and("), stringBuilder, string.Format(CultureInfo.InvariantCulture, "),actor(me,action:{0})))", new object[1] { 1050 }));
				query.SetGraphQuery(text);
			}
			query.SetGraphRankingModel(string.Format(CultureInfo.InvariantCulture, "action:{0},weight:{1},edgeFunc:time,mergeFunc:max", new object[2] { 1045, 1 }));
			query.ForceSetIncludeExternalContent();
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(8402519u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetDocumentsForActivityTags end.");
		}
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetDocumentsByQueryText(string queryText, Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options, int lcid = 0)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(8209229u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetDocumentsByQueryText start.");
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(queryText, options.Top, options.Skip, addFilters: false, lcid, isFillinQuery: true, options.ExcludedItemTypes);
			query.SetFavoriteEdgeGraphQuery();
			query.SetSelectProperties(includeDefaultSelectProperties: true, options.SelectProperties);
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult searchResult = await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false);
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> contentItems = searchResult.ParseContentItems();
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>
			{
				TotalCount = searchResult.TotalResultCount,
				Count = searchResult.ResultCount,
				Offset = options.Skip,
				Results = (contentItems ?? ((IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>)new Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem[0]))
			};
		}
		finally
		{
			ULS.SendTraceTag(8209230u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetDocumentsByQueryText end.");
		}
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag>> GetActivityTagsByQueryText(string queryText, int limit)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(8402520u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetActivityTagsByQueryText start.");
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreateActivityTagSearchingQueryText(queryText), limit, 0, addFilters: false);
			query.SetSelectProperties(includeDefaultSelectProperties: true, Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag.SelectProperties);
			query.ForceSetIncludeExternalContent();
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult searchResult = await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false);
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag>
			{
				TotalCount = searchResult.TotalResultCount,
				Count = searchResult.ResultCount,
				Offset = 0,
				Results = (searchResult.ParseActivityTags() ?? ((IList<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag>)new Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag[0]))
			};
		}
		finally
		{
			ULS.SendTraceTag(8402521u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetActivityTagsByQueryText end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag>> GetFollowedActivityTags(int limit)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(8402522u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetFollowedActivityTags start.");
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, limit, 0, addFilters: false);
			query.QueryTemplate = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreateActivityTagSearchingQueryText();
			query.SetSelectProperties(includeDefaultSelectProperties: true, Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag.SelectProperties);
			query.SetGraphQueryRankingModelFromEdge(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ActivityTagFollow, "time");
			query.SetMeGraphQueryFromEdges(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ActivityTagFollow, new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[0]);
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			query.ForceSetIncludeExternalContent();
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseActivityTags();
		}
		finally
		{
			ULS.SendTraceTag(8402523u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetFollowedActivityTags end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetFavoriteDocuments(int skip, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(8938118u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetFavoriteDocuments start.");
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, limit, skip, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.QueryTemplate = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreateActivityTagSearchingQueryText(null, publicTags: false);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.SetGraphQueryRankingModelFromEdge(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ActivityTagFollow, "time");
			query.SetMeGraphQueryFromEdges(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ActivityTagFollow, new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[0]);
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			query.ForceSetIncludeExternalContent();
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(8938119u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetFavoriteDocuments end.");
		}
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.User> GetPersonByAadObjectId(Guid aadObjectId, Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties properties = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Self, int orgQueryLimit = 50)
	{
		try
		{
			ULS.SendTraceTag(8938120u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPersonByAadObjectId({0}) start.", aadObjectId);
			ValidatePropertiesOfPersonQuery(properties);
			string queryText = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.GetPersonByAadObjectIdQueryText(new List<Guid> { aadObjectId });
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreatePersonQuery(queryText);
			Microsoft.Office.Server.Search.DelveApi.DataModel.User user = await GetUserFromQuery(query, "aadObjectId", aadObjectId).ConfigureAwait(continueOnCapturedContext: false);
			if (user != null && properties != Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Self)
			{
				await GetPersonsOrganization(user, orgQueryLimit, properties).ConfigureAwait(continueOnCapturedContext: false);
			}
			return user;
		}
		finally
		{
			ULS.SendTraceTag(8938121u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPersonByAadObjectId end.");
		}
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.User> GetPersonById(ulong actorId, Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties properties = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Self, int orgQueryLimit = 50)
	{
		try
		{
			ULS.SendTraceTag(7386397u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPersonById({0}) start.", actorId);
			ValidatePropertiesOfPersonQuery(properties);
			Microsoft.Office.Server.Search.DelveApi.DataModel.User user;
			if (properties.HasFlag(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Self))
			{
				string accountNameToValidate = null;
				Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query;
				if (actorId == 0)
				{
					query = dataAccessFactory.CreatePersonQuery();
					if (delveApiContext.ClientPlatform.IsWebClient() && delveApiContext.FlightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebHybrid))
					{
						query.QueryTemplate = "AccountName:{user.preferredname}";
					}
					else
					{
						IIdentity identity = Thread.CurrentPrincipal.Identity;
						CreatePersonMeQuery(identity, query, out accountNameToValidate);
					}
				}
				else
				{
					query = dataAccessFactory.CreatePersonQuery("IndexDocId:" + actorId);
				}
				user = await GetUserFromQuery(query, "actorId", actorId, accountNameToValidate).ConfigureAwait(continueOnCapturedContext: false);
			}
			else
			{
				user = new Microsoft.Office.Server.Search.DelveApi.DataModel.User
				{
					ActorId = actorId
				};
			}
			if (user != null)
			{
				if (actorId == 0)
				{
					user.IsMe = true;
				}
				if (properties != Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.Self)
				{
					await GetPersonsOrganization(user, orgQueryLimit, properties).ConfigureAwait(continueOnCapturedContext: false);
				}
			}
			return user;
		}
		finally
		{
			ULS.SendTraceTag(7386400u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPersonById end.");
		}
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> GetDocumentById(ulong docId, string[] selectProperties = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386401u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetDocumentById({0}) start.", docId);
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery("IndexDocId:" + docId, 100, 0, addFilters: false);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> docs = (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
			if (docs.Count == 0)
			{
				ULS.SendTraceTag(7386402u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "No documents found for docId {0}.", docId);
				return null;
			}
			if (docs.Count > 1)
			{
				ULS.SendTraceTag(7386403u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "Found {0} documents with docId {1}. Expected 1.", docs.Count, docId);
			}
			return docs[0];
		}
		finally
		{
			ULS.SendTraceTag(7386432u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetDocumentById end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetDocumentsByIds(List<ulong> docIds, string[] selectProperties)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(8402524u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetDocumentsByIds({0}) start.", docIds);
			Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory obj = dataAccessFactory;
			string queryText = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreateIndexDocIdsContentQuery(docIds);
			bool addFilters = false;
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = obj.CreateContentQuery(queryText, docIds.Count, 0, addFilters);
			query.SetSelectProperties(includeDefaultSelectProperties: true, selectProperties);
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(8402525u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetDocumentsByIds end.");
		}
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> GetDocumentByQueryText(string queryText, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7698250u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetDocumentByQueryText({0}) start.", queryText);
			string[] embedSelectProperties = new string[1] { "ContentType" };
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(queryText, 100, 0, addFilters: false, 0, isFillinQuery: false, excludedItemTypes);
			query.SetSelectProperties(includeDefaultSelectProperties: true, embedSelectProperties);
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem> docs = (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseEmbedItems();
			if (docs.Count == 0)
			{
				ULS.SendTraceTag(7698251u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "No documents found for queryText {0}.", queryText);
				return null;
			}
			if (docs.Count > 1)
			{
				ULS.SendTraceTag(7698252u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "Found {0} documents with queryText {1}. Expected 1.", docs.Count, queryText);
			}
			return docs.First();
		}
		finally
		{
			ULS.SendTraceTag(7698253u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetDocumentByQueryText end.");
		}
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.User> GetUserMe()
	{
		return GetPersonById(0uL);
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetRecommendedDocumentsAsync(string itemUri, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386433u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetRecommendedDocumentsAsync({0}) start.", itemUri);
			string queryText = "recommendedfor:\"" + itemUri + "\"";
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(queryText, limit, 0, addFilters: true, 0, isFillinQuery: false, excludedItemTypes);
			query.SetSelectProperties(includeDefaultSelectProperties: true, null);
			query.SourceId = "b63ad0fd-3ab4-490d-b556-379dc4a52422";
			query.SortList.Add("LastModifiedTime", Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SortDirection.Descending);
			string graphQuery = string.Format(CultureInfo.InvariantCulture, "actor(ME,or(action:{0},action:{1}))", new object[2] { 1039, 1037 });
			query.SetGraphQuery(graphQuery);
			return (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseContentItems();
		}
		finally
		{
			ULS.SendTraceTag(7386434u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetRecommendedDocumentsAsync end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User>> GetPeopleById(IList<ulong> actorIds, int limit = 10)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386435u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPeopleById({0}) start.", string.Join(",", actorIds));
			string queryText = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreateIndexDocIdsPeopleQuery(actorIds);
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreatePersonQuery(queryText, limit);
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> users = (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParsePeople();
			return users ?? ((IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User>)new Microsoft.Office.Server.Search.DelveApi.DataModel.User[0]);
		}
		finally
		{
			ULS.SendTraceTag(7386436u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPeopleById end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User>> GetPeopleByEmail(IList<string> emails, int limit = 10, bool searchAllEmailProperties = false)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386437u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPeopleByEmail({0}) start.", string.Join(",", emails));
			string queryText = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.GetPersonByEmailQueryText(emails, searchAllEmailProperties);
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreatePersonQuery(queryText, limit);
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> users = (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParsePeople();
			return users ?? ((IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User>)new Microsoft.Office.Server.Search.DelveApi.DataModel.User[0]);
		}
		finally
		{
			ULS.SendTraceTag(7386438u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPeopleByEmail end.");
		}
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.User>> GetPeopleByPartialName(string name, int limit = 10, int offset = 0, int lcid = 0, params string[] excludeIds)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386439u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPeopleByPartialName({0}) start.", name);
			string partialNameQueryText = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.GetPersonByPartialNameKQLQueryText(name, excludeIds);
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreatePersonQuery(partialNameQueryText, limit, offset, null, lcid);
			query.EnableNicknames = true;
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult searchResult = await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false);
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> users = searchResult.ParsePeople();
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.User>
			{
				TotalCount = searchResult.TotalResultCount,
				Count = searchResult.ResultCount,
				Offset = offset,
				Results = (users ?? ((IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User>)new Microsoft.Office.Server.Search.DelveApi.DataModel.User[0]))
			};
		}
		finally
		{
			ULS.SendTraceTag(7386440u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPeopleByPartialName end.");
		}
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User>> GetPeopleRelevantToMe(int limit = 10)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(7386441u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPeopleRelevantToMe start.");
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreatePersonQuery(null, limit);
			query.SetMeGraphQueryFromEdges(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.PeopleRelation, null);
			query.SetGraphQueryRankingModelFromEdge(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.PeopleRelation, "weight");
			query.RankingModelId = "0c77ded8-c3ef-466d-929d-905670ea1d72";
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> users = (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParsePeople();
			return users ?? ((IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User>)new Microsoft.Office.Server.Search.DelveApi.DataModel.User[0]);
		}
		finally
		{
			ULS.SendTraceTag(7386442u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetPeopleRelevantToMe end.");
		}
	}

	public async Task<IDictionary<ulong, IList<string>>> GetTagsForItems(IList<ulong> docIds)
	{
		return (await FetchTagsForItems(docIds))?.ParseTags();
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.Edge>> GetTagsAsEdgesForItems(IList<ulong> docIds)
	{
		return (await FetchTagsForItems(docIds))?.ParseTagEdges();
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag> GetActivityTagByTitle(string title, bool onlyFollowed)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			ULS.SendTraceTag(8402526u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetActivityTagByTitle({0}) start.", title);
			string normalizedTitle = HttpUtility.UrlEncode(title.ToUpper());
			string queryText = $"Path:\"TAG://PUBLIC/?NAME={normalizedTitle}\"";
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(queryText, 1, 0, addFilters: false);
			query.ForceSetIncludeExternalContent();
			if (onlyFollowed)
			{
				query.SetMeGraphQueryFromEdges(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.ActivityTagFollow, new Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType[0]);
			}
			else
			{
				query.SetGraphRankingModel("0c77ded8-c3ef-466d-929d-905670ea1d72");
			}
			ulong? tagId = (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseActivityTagId();
			if (tagId.HasValue)
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag activityTag = new Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag();
				activityTag.Id = tagId.Value;
				activityTag.Title = title;
				return activityTag;
			}
			return null;
		}
		finally
		{
			ULS.SendTraceTag(8402527u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetActivityTagByTitle end.");
		}
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult> FetchTagsForItems(IList<ulong> docIds)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			if (docIds == null || docIds.Count == 0)
			{
				return null;
			}
			ULS.SendTraceTag(7386443u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetTagsForItems({0}) start.", string.Join(",", docIds));
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreateContentQuery(null, 100, 0, addFilters: false);
			query.SetSelectProperties(includeDefaultSelectProperties: false, new string[1] { "Edges" });
			query.ForceSetIncludeExternalContent();
			if (docIds.Count == 1)
			{
				query.SetGraphQuery(string.Format(CultureInfo.InvariantCulture, "actor({0},action:{1})", new object[2]
				{
					docIds[0],
					1046
				}));
			}
			else
			{
				StringBuilder stringBuilder = new StringBuilder("or(");
				foreach (ulong docId in docIds)
				{
					stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "actor({0},action:{1}),", new object[2] { docId, 1046 });
				}
				if (1 <= stringBuilder.Length)
				{
					stringBuilder.Length--;
				}
				stringBuilder.Append(")");
				query.SetGraphQuery(stringBuilder.ToString());
			}
			string graphRankingModel = string.Format(CultureInfo.InvariantCulture, "action:{0},weight:{1},edgeFunc:time,mergeFunc:max", new object[2] { 1046, 1 });
			query.SetGraphRankingModel(graphRankingModel);
			return await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false);
		}
		finally
		{
			ULS.SendTraceTag(7386444u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetTagsForItems end.");
		}
	}

	private async Task GetPersonsOrganization(Microsoft.Office.Server.Search.DelveApi.DataModel.User user, int limit, Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties personProperties)
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query = dataAccessFactory.CreatePersonQuery(null, limit);
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreatePersonsOrganizationQuery(query, user, personProperties);
		(await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParseOrgData(user, personProperties);
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.User> GetUserFromQuery(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query, string propName, object propValue, string accountNameToValidate = null)
	{
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> users = (await queryExecutor.ExecuteQueryAsync(query).ConfigureAwait(continueOnCapturedContext: false)).ParsePeople();
		if (users == null || !users.Any())
		{
			ULS.SendTraceTag(7386398u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "No user found with {0} {1}.", propName, propValue);
			return null;
		}
		if (users.Count > 1)
		{
			ULS.SendTraceTag(7386399u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Found {0} people with {1} {2}. Expected 1.", users.Count, propName, propValue);
		}
		if (!string.IsNullOrEmpty(accountNameToValidate))
		{
			return LocateCorrectUserFromAccountName(users, accountNameToValidate);
		}
		return users[0];
	}

	private static void ValidatePropertiesOfPersonQuery(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties properties)
	{
		if (properties == Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointPersonProperties.None)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidPersonQuery, "Invalid person query.");
		}
	}

	private static void CreatePersonMeQuery(IIdentity identity, Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query, out string accountName)
	{
		if (identity is IClaimsIdentity { IsAuthenticated: not false })
		{
			string name = identity.Name;
			if (!string.IsNullOrEmpty(name))
			{
				accountName = GetPlainAccountName(name);
				string userName = GetUserName(accountName);
				if (!string.IsNullOrEmpty(userName))
				{
					ULS.SendTraceTag(7907235u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Looking up user by UserName property using query");
					query.QueryText = string.Format(CultureInfo.InvariantCulture, "UserName:\"{0}\"", new object[1] { userName });
					return;
				}
				ULS.SendTraceTag(7907264u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "No username could be extracted from principal identity");
			}
		}
		accountName = null;
		ULS.SendTraceTag(7907265u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Looking up user by AccountName property using template");
		query.QueryTemplate = "AccountName:{user.accountname}";
	}

	private static string GetPlainAccountName(string identity)
	{
		return GetRightMostChunk(identity, '|').ToLowerInvariant();
	}

	private static string GetUserName(string accountName)
	{
		return GetRightMostChunk(accountName, '\\').ToLowerInvariant();
	}

	private static string GetRightMostChunk(string input, char separator)
	{
		string[] array = input.Split(separator);
		return array[array.Length - 1];
	}

	private static Microsoft.Office.Server.Search.DelveApi.DataModel.User LocateCorrectUserFromAccountName(IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataModel.User> users, string accountNameToValidate)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.User user = null;
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.User user2 in users)
		{
			if (string.IsNullOrEmpty(user2.AccountName))
			{
				ULS.SendTraceTag(7907266u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "User with ID={0} is missing account name", user2.Id);
				continue;
			}
			string plainAccountName = GetPlainAccountName(user2.AccountName);
			if (plainAccountName.Equals(accountNameToValidate, StringComparison.InvariantCultureIgnoreCase) && (user == null || user2.ActorId > user.ActorId))
			{
				user = user2;
			}
		}
		if (user == null)
		{
			ULS.SendTraceTag(7907267u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "No user found with matching account name");
		}
		return user;
	}
}
