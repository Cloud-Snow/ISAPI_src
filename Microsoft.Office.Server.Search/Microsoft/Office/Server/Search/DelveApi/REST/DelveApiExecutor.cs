using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using System.Web;
using System.Web.Http;
using System.Web.Http.Controllers;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Praise;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Tags;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer;
using Microsoft.Office.Server.Search.DelveApi.Utils;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Flighting;
using Newtonsoft.Json;

namespace Microsoft.Office.Server.Search.DelveApi.REST;

internal class DelveApiExecutor
{
	private readonly Microsoft.Office.Server.Search.DelveApi.MiddleTierApi api;

	private readonly HttpContext httpContext;

	private readonly HttpRequestMessage request;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext;

	public DelveApiExecutor(HttpControllerContext controllerContext, Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory dataAccessFactory, Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext)
	{
		request = controllerContext.Request;
		httpContext = HttpContext.Current;
		api = new Microsoft.Office.Server.Search.DelveApi.MiddleTierApi(dataAccessFactory);
		this.apiContext = apiContext;
	}

	public void PreExecute()
	{
		HttpContext current = HttpContext.Current;
		string requestHeaderValue = current.GetRequestHeaderValue("correlationid");
		if (!string.IsNullOrEmpty(requestHeaderValue))
		{
			if (!Guid.TryParse(requestHeaderValue, out var result))
			{
				string message = string.Format(CultureInfo.InvariantCulture, "Invalid correlation ID '{0}' specified.", new object[1] { requestHeaderValue });
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidCorrelationId, message);
			}
			Guid guid = ULS.CorrelationGet();
			ULS.CorrelationCloseExistingAndStartNew(result);
			ULS.SendTraceTag(7386449u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Switching correlation ID. New={0} Old={1}", result.ToString("D", CultureInfo.InvariantCulture), guid.ToString("D", CultureInfo.InvariantCulture));
		}
	}

	public HttpResponseMessage PostExecute(HttpResponseMessage responseMessage)
	{
		responseMessage.Headers.Add("X-Delve-LatestApiVersion", 1.ToString(CultureInfo.InvariantCulture));
		if (!string.IsNullOrEmpty(apiContext.LatestKnownClientVersion))
		{
			responseMessage.Headers.Add("X-Delve-LatestClientVersion", apiContext.LatestKnownClientVersion);
		}
		return responseMessage;
	}

	public async Task<object> GetUserById(int version, string userId, string expand)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetUserById", TaggingUtilities.ReserveTag(7698255u), TaggingUtilities.ReserveTag(7698256u), TaggingUtilities.ReserveTag(7698257u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			apiContext.ClientTypeScenario = "User";
			object result = await GetUserAsync(version, userId, expand).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698258u), TaggingUtilities.ReserveTag(7698259u));
			throw;
		}
	}

	public async Task<object> GetPeers(int version, string actorId, string top, string skip, string expand)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetPeers", TaggingUtilities.ReserveTag(7698260u), TaggingUtilities.ReserveTag(7698261u), TaggingUtilities.ReserveTag(7698262u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			apiContext.ClientTypeScenario = "Peers";
			object result = await GetUserPropertyAsync(version, actorId, "peers", top, skip, expand).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698263u), TaggingUtilities.ReserveTag(7698264u));
			throw;
		}
	}

	public async Task<object> GetDirects(int version, string actorId, string top, string skip, string expand)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetDirects", TaggingUtilities.ReserveTag(7698265u), TaggingUtilities.ReserveTag(7698266u), TaggingUtilities.ReserveTag(7698267u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			apiContext.ClientTypeScenario = "Directs";
			object result = await GetUserPropertyAsync(version, actorId, "directs", top, skip, expand).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698268u), TaggingUtilities.ReserveTag(7698269u));
			throw;
		}
	}

	public async Task<object> GetManagers(int version, string actorId, string top, string skip, string expand)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetManagers", TaggingUtilities.ReserveTag(7698270u), TaggingUtilities.ReserveTag(7698271u), TaggingUtilities.ReserveTag(7698272u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			apiContext.ClientTypeScenario = "Managers";
			object result = await GetUserPropertyAsync(version, actorId, "managers", top, skip, expand).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698273u), TaggingUtilities.ReserveTag(7698274u));
			throw;
		}
	}

	public async Task<object> GetWorkingWith(int version, string actorId, string top, string skip, string expand)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetWorkingWith", TaggingUtilities.ReserveTag(7698275u), TaggingUtilities.ReserveTag(7698304u), TaggingUtilities.ReserveTag(7698305u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			apiContext.ClientTypeScenario = "WorkingWith";
			object result = await GetUserPropertyAsync(version, actorId, "workingWith", top, skip, expand).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698306u), TaggingUtilities.ReserveTag(7698307u));
			throw;
		}
	}

	public async Task<object> GetCommonColleagues(int version, string actorId, string top, string skip, string expand)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetCommonColleagues", TaggingUtilities.ReserveTag(7698308u), TaggingUtilities.ReserveTag(7698309u), TaggingUtilities.ReserveTag(7698310u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			apiContext.ClientTypeScenario = "CommonColleagues";
			object result = await GetUserPropertyAsync(version, actorId, "commonColleagues", top, skip, expand).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698311u), TaggingUtilities.ReserveTag(7698312u));
			throw;
		}
	}

	public async Task<object> GetRelatedPeople(int version, string actorId, string top, string skip, string expand, string excludedItemTypes)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetRelatedPeople", TaggingUtilities.ReserveTag(7698313u), TaggingUtilities.ReserveTag(7698314u), TaggingUtilities.ReserveTag(7698315u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			apiContext.ClientTypeScenario = "RelatedPeople";
			object result = await GetUserPropertyAsync(version, actorId, "relatedPeople", top, skip, expand, excludedItemTypes).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698316u), TaggingUtilities.ReserveTag(7698317u));
			throw;
		}
	}

	public async Task<object> GetRelatedContentAsync(int version, string docid, string excludedItemTypes)
	{
		Stopwatch stopWatch = Stopwatch.StartNew();
		bool success = false;
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetRelatedContent", TaggingUtilities.ReserveTag(7698318u), TaggingUtilities.ReserveTag(7698319u), TaggingUtilities.ReserveTag(7698320u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			_ = num;
			_ = 0;
			try
			{
				apiContext.ClientTypeScenario = "RelatedContent";
				Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options = new Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions(10);
				options.AddNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItemTidbit);
				IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypesList = ParseExcludedItemTypesString(excludedItemTypes);
				Microsoft.Office.Server.Search.DelveApi.DataModel.RelatedContent convertedResult = ConvertToVersion(await api.GetRelatedContent(docid, options, excludedItemTypesList).ConfigureAwait(continueOnCapturedContext: false), version);
				success = true;
				monitor.Success();
				return convertedResult;
			}
			catch (Exception e)
			{
				monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698321u), TaggingUtilities.ReserveTag(7698322u));
				throw;
			}
		}
		finally
		{
			KeyValuePair<string, string>[] parameters = new KeyValuePair<string, string>[1]
			{
				new KeyValuePair<string, string>("docid", docid)
			};
			CreateUsageLogData(success, stopWatch, version, "GetRelatedContent", parameters);
		}
	}

	private async Task<object> GetUserAsync(int version, string userId, string expand)
	{
		Stopwatch stopWatch = Stopwatch.StartNew();
		bool success = false;
		Microsoft.Office.Server.Search.DelveApi.DataModel.User result;
		try
		{
			if (string.IsNullOrEmpty(userId))
			{
				throw Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.InvalidArgumentException(userId, "id");
			}
			Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options = new Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions(1);
			ParseExpandProperty(expand, delegate(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty navigationProperty, string[] navigationPropertyString)
			{
				if (navigationProperty == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserPeopleRecentActivity)
				{
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidExpandValue, "Invalid property 'RecentActivity' found in expand parameter.");
				}
				ParseTopAndSkipFromExpandProperty(navigationPropertyString, out var top, out var skip, 5);
				options.AddNavigationProperty(navigationProperty, top, skip);
			});
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> users = await api.GetPeople(userId, getUserProperties: true, options).ConfigureAwait(continueOnCapturedContext: false);
			if (users == null)
			{
				throw HttpObjectNullException();
			}
			result = SafeReturnResult(users.FirstOrDefault());
			success = true;
		}
		finally
		{
			KeyValuePair<string, string>[] parameters = new KeyValuePair<string, string>[2]
			{
				new KeyValuePair<string, string>("expand", expand),
				new KeyValuePair<string, string>("userId", userId)
			};
			CreateUsageLogData(success, stopWatch, version, "GetUser", parameters);
		}
		return ConvertToVersion(result, version);
	}

	private async Task<object> GetUserPropertyAsync(int version, string userId, string userProperty, string topString, string skipString, string expand, string excludedItemTypes = null)
	{
		if (string.IsNullOrEmpty(userId))
		{
			throw Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.InvalidArgumentException(userId, "id");
		}
		Stopwatch stopWatch = Stopwatch.StartNew();
		bool success = false;
		try
		{
			int top = ParseValueString(topString, 5, "top");
			int skip = ParseValueString(skipString, 0, "skip");
			Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options = new Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions(1);
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty navigationProperty = GetNavigationPropertyFromString(userProperty);
			if (navigationProperty == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.None)
			{
				string message = string.Format(CultureInfo.InvariantCulture, "Invalid value '{0}' as expand paramater.", new object[1] { userProperty });
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidExpandValue, message);
			}
			options.AddNavigationProperty(navigationProperty, top, skip);
			ParseExpandProperty(expand, delegate(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty navigationProp, string[] navigationPropertyString)
			{
				if (navigationProp == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserPeopleRecentActivity)
				{
					ParseTopAndSkipFromExpandProperty(navigationPropertyString, out var top2, out var skip2, 1);
					options.AddNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserPeopleRecentActivity, top2, skip2);
				}
			});
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> users = await api.GetPeople(userId, getUserProperties: false, options).ConfigureAwait(continueOnCapturedContext: false);
			if (users == null || !users.Any())
			{
				throw HttpObjectNullException();
			}
			Microsoft.Office.Server.Search.DelveApi.DataModel.User user = users.First();
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> resultUsers;
			switch (navigationProperty)
			{
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserPeers:
				resultUsers = ConvertToVersion(user.Peers, version);
				break;
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserDirects:
				resultUsers = ConvertToVersion(user.Directs, version);
				break;
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserManagers:
				resultUsers = ConvertToVersion(user.Managers, version);
				break;
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserWorkingWith:
				resultUsers = ConvertToVersion(user.WorkingWith, version);
				break;
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserCommonColleagues:
				resultUsers = ConvertToVersion(user.CommonColleagues, version);
				break;
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserRelatedPeople:
				resultUsers = ConvertToVersion(user.RelatedPeople, version);
				break;
			default:
			{
				string message2 = string.Format(CultureInfo.InvariantCulture, "Unsupported value '{0}' as expand paramater.", new object[1] { userProperty });
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidExpandValue, message2);
			}
			}
			Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions.MiddleTierNavigationOptions recentActivityOptions;
			if (resultUsers == null)
			{
				resultUsers = new Microsoft.Office.Server.Search.DelveApi.DataModel.User[0];
			}
			else if (options.TryGetNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserPeopleRecentActivity, out recentActivityOptions))
			{
				IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypesList = ParseExcludedItemTypesString(excludedItemTypes);
				await api.ExpandRecentActivity(resultUsers, recentActivityOptions, excludedItemTypesList).ConfigureAwait(continueOnCapturedContext: false);
			}
			success = true;
			return resultUsers;
		}
		finally
		{
			KeyValuePair<string, string>[] parameters = new KeyValuePair<string, string>[5]
			{
				new KeyValuePair<string, string>("expand", expand),
				new KeyValuePair<string, string>("userId", userId),
				new KeyValuePair<string, string>("userproperty", userProperty),
				new KeyValuePair<string, string>("top", topString),
				new KeyValuePair<string, string>("skip", skipString)
			};
			CreateUsageLogData(success, stopWatch, version, "GetUserProperty", parameters);
		}
	}

	public async Task<object> GetBoardsAsync(int version, string actorId, string boardName, string expand, string topString, string skipString, string extraProperties, string activityTagIds, string queryFilter, string excludedItemTypes)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetBoards", TaggingUtilities.ReserveTag(7698323u), TaggingUtilities.ReserveTag(7698324u), TaggingUtilities.ReserveTag(7698325u));
		if (string.IsNullOrEmpty(actorId))
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7698326u), "ActorId cannot be null or empty.");
			throw new ArgumentNullException("actorId", "ActorId cannot be null or empty.");
		}
		Stopwatch stopWatch = Stopwatch.StartNew();
		Microsoft.Office.Server.Search.DelveApi.BoardQueryOptions boardOptions = new Microsoft.Office.Server.Search.DelveApi.BoardQueryOptions
		{
			BoardName = boardName
		};
		if (!string.IsNullOrEmpty(activityTagIds))
		{
			if (!string.IsNullOrEmpty(boardName))
			{
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "boardName cannot be set when using activityTagIds.");
			}
			boardOptions.BoardName = "activitytags";
			boardOptions.SetActivityTags(activityTagIds);
		}
		if (string.IsNullOrEmpty(boardOptions.BoardName))
		{
			string[] knownFeeds = Microsoft.Office.Server.Search.DelveApi.DelveConstants.KnownFeeds;
			CreateUsageLogData(true, stopWatch, version, "GetBoards");
			monitor.Success();
			return knownFeeds;
		}
		SetBoardClientTypeScenario(boardOptions.BoardName);
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.Board> boards = null;
		bool success = false;
		try
		{
			int num = default(int);
			_ = num;
			_ = 0;
			try
			{
				int top = ParseValueString(topString, 5, "top");
				int skip = ParseValueString(skipString, 0, "skip");
				Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options = new Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions(int.MaxValue);
				options.AddNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItems, top, skip);
				options.SetSelectProperties(extraProperties);
				options.QueryFilter = queryFilter;
				options.ExcludedItemTypes = ParseExcludedItemTypesString(excludedItemTypes);
				boardOptions.QueryOptions = options;
				ParseContentItemsExpandProperty(expand, options);
				boards = await api.GetFeeds(actorId, boardOptions).ConfigureAwait(continueOnCapturedContext: false);
				IList<Microsoft.Office.Server.Search.DelveApi.DataModel.Board> convertedBoards = ConvertToVersion(boards, version);
				success = true;
				monitor.Success();
				return convertedBoards;
			}
			catch (Exception e)
			{
				monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698327u), TaggingUtilities.ReserveTag(7698328u));
				throw;
			}
		}
		finally
		{
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			dictionary.Add("expand", expand);
			dictionary.Add("actorid", actorId);
			dictionary.Add("top", topString);
			dictionary.Add("skip", skipString);
			dictionary.Add("boardnames", boardOptions.BoardName);
			dictionary.Add("queryFilter", queryFilter);
			dictionary.Add("activityTagIds", activityTagIds);
			Dictionary<string, string> dictionary2 = dictionary;
			if (boards != null)
			{
				foreach (IGrouping<string, Microsoft.Office.Server.Search.DelveApi.DataModel.Board> item in from b in boards
					group b by b.Name)
				{
					Microsoft.Office.Server.Search.DelveApi.DataModel.Board board = item.FirstOrDefault();
					if (board == null || board.Items == null)
					{
						continue;
					}
					string key = string.Format(CultureInfo.InvariantCulture, "itemsperboard:{0}", new object[1] { board.Name });
					dictionary2.Add(key, board.Items.Count.ToString(CultureInfo.InvariantCulture));
					foreach (IGrouping<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType, Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> item2 in from x in board.Items
						group x by x.ItemType)
					{
						string key2 = string.Format(CultureInfo.InvariantCulture, "filetypesperboard:{0}:{1}", new object[2] { board.Name, item2.Key });
						dictionary2.Add(key2, item2.Count().ToString(CultureInfo.InvariantCulture));
					}
				}
			}
			CreateUsageLogData(success, stopWatch, version, "GetBoards", dictionary2.ToArray());
		}
	}

	private void SetBoardClientTypeScenario(string boardName)
	{
		switch (boardName)
		{
		case "infeed":
			apiContext.ClientTypeScenario = "HomeFeed";
			break;
		case "modified":
			apiContext.ClientTypeScenario = "Modified";
			break;
		case "trending":
			apiContext.ClientTypeScenario = "Trending";
			break;
		case "activitytags":
			apiContext.ClientTypeScenario = "DocumentsForTag";
			break;
		default:
			apiContext.ClientTypeScenario = "Other";
			break;
		}
	}

	public async Task<object> ActivityTagSearchAsync(int version, string queryText, string topString)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-ActivityTagSearch", TaggingUtilities.ReserveTag(8402574u), TaggingUtilities.ReserveTag(8402575u), TaggingUtilities.ReserveTag(8402576u));
		if (string.IsNullOrEmpty(queryText))
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(8402577u), "The queryText parameter cannot be empty");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.EmptySearchQuery, "The queryText parameter cannot be empty");
		}
		apiContext.ClientTypeScenario = "ActivityTagSearch";
		Stopwatch stopWatch = Stopwatch.StartNew();
		bool success = false;
		try
		{
			int num = default(int);
			_ = num;
			_ = 0;
			try
			{
				int top = ParseValueString(topString, 5, "top");
				Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag> convertedResults = ConvertToVersion(await api.GetActivityTagsByQueryText(queryText, top), version);
				success = true;
				monitor.Success();
				return convertedResults;
			}
			catch (Exception e)
			{
				monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8402578u), TaggingUtilities.ReserveTag(8402579u));
				throw;
			}
		}
		finally
		{
			KeyValuePair<string, string>[] parameters = new KeyValuePair<string, string>[2]
			{
				new KeyValuePair<string, string>("top", topString),
				new KeyValuePair<string, string>("querytext", queryText)
			};
			CreateUsageLogData(success, stopWatch, version, "ActivityTagSearch", parameters);
		}
	}

	public async Task<object> PeopleSearchAsync(int version, string queryText, string excludeIds, string topString, string skipString, string lcidString)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-PeopleSearch", TaggingUtilities.ReserveTag(7698329u), TaggingUtilities.ReserveTag(7698330u), TaggingUtilities.ReserveTag(7698331u));
		if (string.IsNullOrEmpty(queryText))
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7698332u), "The queryText parameter cannot be empty.");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.EmptySearchQuery, "The queryText parameter cannot be empty.");
		}
		apiContext.ClientTypeScenario = "PeopleSearch";
		Stopwatch stopWatch = Stopwatch.StartNew();
		bool success = false;
		try
		{
			int num = default(int);
			_ = num;
			_ = 0;
			try
			{
				int top = ParseValueString(topString, 5, "top");
				int skip = ParseValueString(skipString, 0, "skip");
				int lcid = ParseValueString(lcidString, 0, "lcid");
				string[] excludeIdsList = null;
				if (!string.IsNullOrEmpty(excludeIds))
				{
					excludeIdsList = (from x in excludeIds.Split(',')
						where !string.IsNullOrWhiteSpace(x)
						select x).ToArray();
				}
				Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.User> convertedResults = ConvertToVersion(await api.GetPeopleByPartialName(queryText, top, skip, lcid, excludeIdsList).ConfigureAwait(continueOnCapturedContext: false), version);
				success = true;
				monitor.Success();
				return convertedResults;
			}
			catch (Exception e)
			{
				monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698333u), TaggingUtilities.ReserveTag(7698334u));
				throw;
			}
		}
		finally
		{
			KeyValuePair<string, string>[] parameters = new KeyValuePair<string, string>[3]
			{
				new KeyValuePair<string, string>("top", topString),
				new KeyValuePair<string, string>("skip", skipString),
				new KeyValuePair<string, string>("querytext", queryText)
			};
			CreateUsageLogData(success, stopWatch, version, "PeopleSearch", parameters);
		}
	}

	public async Task<object> DocumentsSearchAsync(int version, string queryText, string topString, string skipString, string lcidString, string extraProperties, string excludedItemTypes, string expand)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-DocumentsSearch", TaggingUtilities.ReserveTag(8209242u), TaggingUtilities.ReserveTag(8209243u), TaggingUtilities.ReserveTag(8209244u));
		if (string.IsNullOrEmpty(queryText))
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(8209245u), "The queryText parameter cannot be empty.");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.EmptySearchQuery, "The queryText parameter cannot be empty.");
		}
		apiContext.ClientTypeScenario = "DocumentsSearch";
		Stopwatch stopWatch = Stopwatch.StartNew();
		bool success = false;
		try
		{
			int num = default(int);
			_ = num;
			_ = 0;
			try
			{
				int top = ParseValueString(topString, 10, "top");
				int skip = ParseValueString(skipString, 0, "skip");
				int lcid = ParseValueString(lcidString, 0, "lcid");
				Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options = new Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions(top)
				{
					Skip = skip
				};
				options.SetSelectProperties(extraProperties);
				options.ExcludedItemTypes = ParseExcludedItemTypesString(excludedItemTypes);
				ParseContentItemsExpandProperty(expand, options);
				Microsoft.Office.Server.Search.DelveApi.DataModel.SearchResult<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> convertedResults = ConvertToVersion(await api.GetDocumentsByQueryText(queryText, options, lcid).ConfigureAwait(continueOnCapturedContext: false), version);
				success = true;
				monitor.Success();
				return convertedResults;
			}
			catch (Exception e)
			{
				monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8209246u), TaggingUtilities.ReserveTag(8209247u));
				throw;
			}
		}
		finally
		{
			KeyValuePair<string, string>[] parameters = new KeyValuePair<string, string>[4]
			{
				new KeyValuePair<string, string>("top", topString),
				new KeyValuePair<string, string>("skip", skipString),
				new KeyValuePair<string, string>("querytext", queryText),
				new KeyValuePair<string, string>("lcid", lcidString)
			};
			CreateUsageLogData(success, stopWatch, version, "DocumentsSearch", parameters);
		}
	}

	public async Task<object> GetDelveEnabledAsync(int version)
	{
		Stopwatch stopwatch = Stopwatch.StartNew();
		Microsoft.Office.Server.Search.DelveApi.DataModel.UserServiceAvailability availability = null;
		bool success = false;
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetDelveEnabled", TaggingUtilities.ReserveTag(7698335u), TaggingUtilities.ReserveTag(7698336u), TaggingUtilities.ReserveTag(7698337u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			_ = num;
			_ = 0;
			try
			{
				availability = await api.GetDelveAvailabilityStatus().ConfigureAwait(continueOnCapturedContext: false);
				Microsoft.Office.Server.Search.DelveApi.DataModel.UserServiceAvailability convertedAvailability = ConvertToVersion(availability, version);
				success = true;
				monitor.Success();
				return convertedAvailability;
			}
			catch (Exception e)
			{
				monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698338u), TaggingUtilities.ReserveTag(7698339u));
				throw;
			}
		}
		finally
		{
			KeyValuePair<string, string>[] parameters = null;
			if (success)
			{
				parameters = new KeyValuePair<string, string>[2]
				{
					new KeyValuePair<string, string>("status", availability.Status.ToString(CultureInfo.InvariantCulture)),
					new KeyValuePair<string, string>("description", availability.Description)
				};
			}
			CreateUsageLogData(success, stopwatch, version, "DelveEnabled", parameters);
		}
	}

	public async Task<object> GetGroupById(int version, string groupId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetGroupById", TaggingUtilities.ReserveTag(8754585u), TaggingUtilities.ReserveTag(8754586u), TaggingUtilities.ReserveTag(8754587u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			Guid groupIdGuid = groupId.ValidateAndParseGuid("groupId", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidGroupId);
			Microsoft.Office.Server.Search.DelveApi.DataModel.ModernGroup group = await api.GetModernGroupInfo(groupIdGuid).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return group;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8938126u), TaggingUtilities.ReserveTag(8938127u));
			throw;
		}
	}

	public async Task<object> GetAllUserGroups(int version, string userId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetAllUserGroups", TaggingUtilities.ReserveTag(8938128u), TaggingUtilities.ReserveTag(8938129u), TaggingUtilities.ReserveTag(8938130u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			Guid userIdGuid = userId.ValidateAndParseGuid("userId", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidUserId);
			List<Microsoft.Office.Server.Search.DelveApi.DataModel.ModernGroup> list = (await api.GetAllUserGroups(userIdGuid).ConfigureAwait(continueOnCapturedContext: false)) as List<Microsoft.Office.Server.Search.DelveApi.DataModel.ModernGroup>;
			List<Microsoft.Office.Server.Search.DelveApi.DataModel.ModernGroup> groups = list;
			monitor.Success();
			return groups;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8938131u), TaggingUtilities.ReserveTag(8938132u));
			throw;
		}
	}

	public async Task<bool> IsUserGroupMember(int version, string groupId, string userId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-IsUserGroupMember", TaggingUtilities.ReserveTag(8938133u), TaggingUtilities.ReserveTag(8938134u), TaggingUtilities.ReserveTag(8938135u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			Guid groupIdGuid = groupId.ValidateAndParseGuid("groupId", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidGroupId);
			Guid userIdGuid = userId.ValidateAndParseGuid("userId", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidUserId);
			bool success = await api.IsUserGroupMember(groupIdGuid, userIdGuid).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return success;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8938136u), TaggingUtilities.ReserveTag(8938137u));
			throw;
		}
	}

	public async Task<bool> IsUserGroupOwner(int version, string groupId, string userId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-IsUserGroupOwner", TaggingUtilities.ReserveTag(8938138u), TaggingUtilities.ReserveTag(8938139u), TaggingUtilities.ReserveTag(8938140u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			Guid groupIdGuid = groupId.ValidateAndParseGuid("groupId", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidGroupId);
			Guid userIdGuid = userId.ValidateAndParseGuid("userId", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidUserId);
			bool success = await api.IsUserGroupOwner(groupIdGuid, userIdGuid).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return success;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8938141u), TaggingUtilities.ReserveTag(8938142u));
			throw;
		}
	}

	public async Task<bool> AddUserToGroup(int version, string groupId, string userId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-AddUserToGroup", TaggingUtilities.ReserveTag(8938143u), TaggingUtilities.ReserveTag(8938144u), TaggingUtilities.ReserveTag(8938145u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			Guid groupIdGuid = groupId.ValidateAndParseGuid("groupId", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidGroupId);
			Guid userIdGuid = userId.ValidateAndParseGuid("userId", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidUserId);
			bool success = await api.AddUserToGroup(groupIdGuid, userIdGuid).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return success;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8938146u), TaggingUtilities.ReserveTag(8938147u));
			throw;
		}
	}

	public async Task<bool> RemoveUserFromGroup(int version, string groupId, string userId)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-RemoveUserFromGroup", TaggingUtilities.ReserveTag(8938176u), TaggingUtilities.ReserveTag(8938177u), TaggingUtilities.ReserveTag(8938178u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			Guid groupIdGuid = groupId.ValidateAndParseGuid("groupId", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidGroupId);
			Guid userIdGuid = userId.ValidateAndParseGuid("userId", Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidUserId);
			bool success = await api.RemoveUserFromGroup(groupIdGuid, userIdGuid).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return success;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8754588u), TaggingUtilities.ReserveTag(8754589u));
			throw;
		}
	}

	public async Task<object> GetActivityTagsForDocuments(int version, string documentIds)
	{
		Stopwatch stopWatch = Stopwatch.StartNew();
		bool success = false;
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetTagsForDocuments", TaggingUtilities.ReserveTag(8209248u), TaggingUtilities.ReserveTag(8209249u), TaggingUtilities.ReserveTag(8209250u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			_ = num;
			_ = 0;
			try
			{
				apiContext.ClientTypeScenario = "TagsForDocuments";
				List<ulong> docIds = ParseAndValidateDocumentIds(documentIds);
				List<Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ContentItemActivityTags> convertedResult = (await api.GetActivityTagsForDocuments(docIds).ConfigureAwait(continueOnCapturedContext: false)).Select((Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ContentItemActivityTags t) => ConvertToVersion(t, version)).ToList();
				success = true;
				monitor.Success();
				return convertedResult;
			}
			catch (Exception e)
			{
				monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8209251u), TaggingUtilities.ReserveTag(8209280u));
				throw;
			}
		}
		finally
		{
			KeyValuePair<string, string>[] parameters = new KeyValuePair<string, string>[1]
			{
				new KeyValuePair<string, string>("documentIds", documentIds)
			};
			CreateUsageLogData(success, stopWatch, version, "GetTagsForDocuments", parameters);
		}
	}

	public async Task<object> GetActivityTagByTitle(int version, string title, bool onlyFollowed)
	{
		Stopwatch stopWatch = Stopwatch.StartNew();
		bool success = false;
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetActivityTagByTitle", TaggingUtilities.ReserveTag(8402580u), TaggingUtilities.ReserveTag(8402581u), TaggingUtilities.ReserveTag(8402582u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			_ = num;
			_ = 0;
			try
			{
				apiContext.ClientTypeScenario = "TagLookup";
				if (string.IsNullOrEmpty(title))
				{
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "The title parameter cannot be empty.");
				}
				Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag tagResult = await api.GetActivityTagByTitle(title, onlyFollowed).ConfigureAwait(continueOnCapturedContext: false);
				Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag convertedTagResult = null;
				if (tagResult != null)
				{
					convertedTagResult = ConvertToVersion(tagResult, version);
				}
				success = true;
				monitor.Success();
				return convertedTagResult;
			}
			catch (Exception e)
			{
				monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8402583u), TaggingUtilities.ReserveTag(8402584u));
				throw;
			}
		}
		finally
		{
			KeyValuePair<string, string>[] parameters = new KeyValuePair<string, string>[1]
			{
				new KeyValuePair<string, string>("title", title)
			};
			CreateUsageLogData(success, stopWatch, version, "GetActivityTagByTitle", parameters);
		}
	}

	public async Task<object> GetFollowedActivityTags(int version, string topString)
	{
		Stopwatch stopWatch = Stopwatch.StartNew();
		bool success = false;
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetFollowedActivityTags", TaggingUtilities.ReserveTag(8402585u), TaggingUtilities.ReserveTag(8402586u), TaggingUtilities.ReserveTag(8402587u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			_ = num;
			_ = 0;
			try
			{
				int top = ParseValueString(topString, 5, "top");
				apiContext.ClientTypeScenario = "ActivityTagsFollowed";
				Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag[] convertedResults = (await api.GetFollowedActivityTags(top).ConfigureAwait(continueOnCapturedContext: false)).Select((Microsoft.Office.Server.Search.DelveApi.DataModel.Tags.ActivityTag t) => ConvertToVersion(t, version)).ToArray();
				success = true;
				monitor.Success();
				return convertedResults;
			}
			catch (Exception e)
			{
				monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8402588u), TaggingUtilities.ReserveTag(8402589u));
				throw;
			}
		}
		finally
		{
			CreateUsageLogData(success, stopWatch, version, "GetFollowedActivityTags");
		}
	}

	public async Task<bool> SendShownSignalAsync(int version, RequestSignal requestSignal)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-PostShownSignal", TaggingUtilities.ReserveTag(7698368u), TaggingUtilities.ReserveTag(7698369u), TaggingUtilities.ReserveTag(7698370u));
		if (requestSignal == null)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7698371u), "Signal payload was empty.");
			throw new ArgumentNullException("requestSignal", "Signal payload was empty.");
		}
		try
		{
			bool success = await SendSignal(RequestSignalType.Shown, requestSignal).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return success;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698372u), TaggingUtilities.ReserveTag(7698373u));
			throw;
		}
	}

	public async Task<bool> SendClickedSignalAsync(int version, RequestSignal requestSignal)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-PostClickedSignal", TaggingUtilities.ReserveTag(7698374u), TaggingUtilities.ReserveTag(7698375u), TaggingUtilities.ReserveTag(7698376u));
		if (requestSignal == null)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7698377u), "Signal payload was empty.");
			throw new ArgumentNullException("requestSignal", "Signal payload was empty.");
		}
		try
		{
			bool success = await SendSignal(RequestSignalType.Clicked, requestSignal).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return success;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698378u), TaggingUtilities.ReserveTag(7698379u));
			throw;
		}
	}

	public async Task<bool> SendElevatedSignalAsync(int version, RequestSignal requestSignal)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-PostElevatedSignal", TaggingUtilities.ReserveTag(7698380u), TaggingUtilities.ReserveTag(7698381u), TaggingUtilities.ReserveTag(7698382u));
		if (requestSignal == null)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7698383u), "Signal payload was empty.");
			throw new ArgumentNullException("requestSignal", "Signal payload was empty.");
		}
		try
		{
			bool success = await SendSignal(RequestSignalType.Elevated, requestSignal).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return success;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698384u), TaggingUtilities.ReserveTag(7698385u));
			throw;
		}
	}

	public async Task<bool> SendFeedConsumedSignal(int version)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-PostFeedConsumedSignal", TaggingUtilities.ReserveTag(7698386u), TaggingUtilities.ReserveTag(7698387u), TaggingUtilities.ReserveTag(7698388u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			bool success = await SendSignal(RequestSignalType.FeedConsumed).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return success;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698389u), TaggingUtilities.ReserveTag(7698390u));
			throw;
		}
	}

	public async Task<bool> SendSignalBatchAsync(int version, RequestSignal[] requestSignals)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-PostSignals", TaggingUtilities.ReserveTag(7907278u), TaggingUtilities.ReserveTag(7907279u), TaggingUtilities.ReserveTag(7907280u));
		if (requestSignals == null)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7907281u), "Signal payload was empty.");
			throw new ArgumentNullException("requestSignals", "Signal payload was empty.");
		}
		if (requestSignals.Length == 0)
		{
			monitor.Success();
			return true;
		}
		try
		{
			bool success = await api.SendSignals(requestSignals).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return success;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7907282u), TaggingUtilities.ReserveTag(7907283u));
			throw;
		}
	}

	public async Task<bool> GetUserProfileSettings(int version, int flag)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetUserProfileSettings", TaggingUtilities.ReserveTag(7698391u), TaggingUtilities.ReserveTag(7698392u), TaggingUtilities.ReserveTag(7698393u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			bool result = await api.GetUserProfileSettings(flag).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698394u), TaggingUtilities.ReserveTag(7698395u));
			throw;
		}
	}

	public async Task<bool> SetUserProfileSettings(int version, int flag, bool flagValue)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-SetUserProfileSettings", TaggingUtilities.ReserveTag(7698396u), TaggingUtilities.ReserveTag(7698397u), TaggingUtilities.ReserveTag(7698398u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			bool result = await api.SetUserProfileSettings(flag, flagValue).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698399u), TaggingUtilities.ReserveTag(7698400u));
			throw;
		}
	}

	public async Task<object> GetYammerCommentCounts(int version, IEnumerable<string> urls)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetYammerCommentCounts", TaggingUtilities.ReserveTag(7698401u), TaggingUtilities.ReserveTag(7698402u), TaggingUtilities.ReserveTag(7698403u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer.YammerCommentCountResponse result = ConvertToVersion(await api.GetYammerCommentCounts(urls.ToList()).ConfigureAwait(continueOnCapturedContext: false), version);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698432u), TaggingUtilities.ReserveTag(7698433u));
			throw;
		}
	}

	public async Task<object> GetPraiseAsync(int version, string userName, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection direction, DateTime? startDate, DateTime? endDate)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetPraiseAsync", TaggingUtilities.ReserveTag(7907284u), TaggingUtilities.ReserveTag(7907285u), TaggingUtilities.ReserveTag(7907286u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem[] praiseItems = await api.GetPraiseAsync(userName, direction, startDate, endDate).ConfigureAwait(continueOnCapturedContext: false);
			for (int i = 0; i < praiseItems.Length; i++)
			{
				praiseItems[i] = ConvertToVersion(praiseItems[i], version);
			}
			monitor.Success();
			return praiseItems;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7907287u), TaggingUtilities.ReserveTag(7907288u));
			throw;
		}
	}

	public object PostPraise(int version, string userName, int? badgeId, string message, bool? skipEmailNotification)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveApi-Request-PostPraise", TaggingUtilities.ReserveTag(7907289u), TaggingUtilities.ReserveTag(7907290u), TaggingUtilities.ReserveTag(7907291u));
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem value = api.PostPraise(userName, badgeId, message, skipEmailNotification);
			value = ConvertToVersion(value, version);
			sPReliabilityMonitor.Success();
			return value;
		}
		catch (Exception e)
		{
			sPReliabilityMonitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7907292u), TaggingUtilities.ReserveTag(7907293u));
			throw;
		}
	}

	public object SetPraiseLikeUnlike(int version, Guid praiseId, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseLikeChange like)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveApi-Request-SetPraiseLikeUnlike", TaggingUtilities.ReserveTag(7907294u), TaggingUtilities.ReserveTag(7907295u), TaggingUtilities.ReserveTag(7907296u));
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem value = api.SetPraiseLikeUnlike(praiseId, like);
			value = ConvertToVersion(value, version);
			sPReliabilityMonitor.Success();
			return value;
		}
		catch (Exception e)
		{
			sPReliabilityMonitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7907297u), TaggingUtilities.ReserveTag(7907298u));
			throw;
		}
	}

	public async Task<object> GetEmbedDataAsync(int version, Uri url)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetEmbedData", TaggingUtilities.ReserveTag(7698434u), TaggingUtilities.ReserveTag(7698435u), TaggingUtilities.ReserveTag(7698436u));
		if (url == null)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7698437u), "URL must be provided.");
			throw new ArgumentNullException("url", "URL must be provided.");
		}
		Stopwatch stopWatch = Stopwatch.StartNew();
		if (!apiContext.FlightConfiguration.IsFlightEnabled(ExpFeatureId.DelveEmbed))
		{
			ULS.SendTraceTag(7698438u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveEmbed flight is not active.");
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7698439u), "DelveEmbed flight is not active.");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidRequest, "Requested path not found.");
		}
		bool success = false;
		try
		{
			int num = default(int);
			_ = num;
			_ = 0;
			try
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem item = await api.GetEmbedDocumentRepresentation(url).ConfigureAwait(continueOnCapturedContext: false);
				if (item != null)
				{
					Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.EmbedItem result = ConvertToVersion(item, version);
					success = true;
					monitor.Success();
					return result;
				}
				string invalidUrlMessage = string.Format(CultureInfo.InvariantCulture, "The string '{0}' specified in the request does not belong to a valid domain supported by DelveEmbed.", new object[1] { url });
				ULS.SendTraceTag(7698441u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, invalidUrlMessage);
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidItemURL, invalidUrlMessage);
			}
			catch (Exception e)
			{
				monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(7698442u), TaggingUtilities.ReserveTag(7698443u));
				throw;
			}
		}
		finally
		{
			CreateUsageLogData(success, stopWatch, version, "DelveEmbed");
		}
	}

	public object GetExchangeAttachmentById(int version, string attachmentId)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveApi-Request-GetExchangeAttachmentById", TaggingUtilities.ReserveTag(7698444u), TaggingUtilities.ReserveTag(7698445u), TaggingUtilities.ReserveTag(7698446u));
		if (string.IsNullOrEmpty(attachmentId))
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7698448u), "AttachmentId must be provided.");
			throw new ArgumentNullException("attachmentId", "AttachmentId must be provided.");
		}
		Stopwatch stopWatch = Stopwatch.StartNew();
		string text = null;
		string value = null;
		bool success = false;
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.DelveAttachment exchangeAttachmentById = api.GetExchangeAttachmentById(attachmentId);
			text = exchangeAttachmentById.ContentType;
			value = exchangeAttachmentById.FileSize.ToString(CultureInfo.InvariantCulture);
			Stream content = new MemoryStream(exchangeAttachmentById.Content);
			HttpResponseMessage httpResponseMessage = new HttpResponseMessage(HttpStatusCode.OK);
			httpResponseMessage.Content = new StreamContent(content);
			httpResponseMessage.Content.Headers.ContentType = new MediaTypeHeaderValue(text);
			success = true;
			sPReliabilityMonitor.Success();
			return httpResponseMessage;
		}
		catch (Exception e)
		{
			sPReliabilityMonitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8209281u), TaggingUtilities.ReserveTag(7698449u));
			throw;
		}
		finally
		{
			string value2 = ((attachmentId.Length > 4) ? attachmentId.Substring(0, 3) : "n/a");
			KeyValuePair<string, string>[] parameters = new KeyValuePair<string, string>[3]
			{
				new KeyValuePair<string, string>("attachmentsize", value),
				new KeyValuePair<string, string>("attachmentcontenttype", text),
				new KeyValuePair<string, string>("attachmentidtype", value2)
			};
			CreateUsageLogData(success, stopWatch, version, "GetExchangeAttachmentById", parameters);
		}
	}

	public async Task<object> GetDocuments(int version, string documentIds, string extraProperties)
	{
		Stopwatch stopWatch = Stopwatch.StartNew();
		bool success = false;
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetDocuments", TaggingUtilities.ReserveTag(8402590u), TaggingUtilities.ReserveTag(8402591u), TaggingUtilities.ReserveTag(8402592u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			_ = num;
			_ = 0;
			try
			{
				apiContext.ClientTypeScenario = "DocumentsByIds";
				List<ulong> docIds = ParseAndValidateDocumentIds(documentIds);
				string[] selectProperties = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.ConvertQueryStringParameterToArray(extraProperties);
				IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> convertedDocs = (await api.GetDocuments(docIds, selectProperties).ConfigureAwait(continueOnCapturedContext: false)).Select((Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem d) => ConvertToVersion(d, version)).ToList();
				success = true;
				monitor.Success();
				return convertedDocs;
			}
			catch (Exception e)
			{
				monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8402593u), TaggingUtilities.ReserveTag(8402594u));
				throw;
			}
		}
		finally
		{
			KeyValuePair<string, string>[] parameters = new KeyValuePair<string, string>[2]
			{
				new KeyValuePair<string, string>("documentIds", documentIds),
				new KeyValuePair<string, string>("extraProperties", extraProperties)
			};
			CreateUsageLogData(success, stopWatch, version, "GetDocuments", parameters);
		}
	}

	public async Task<object> FollowOrUnfollowDocument(int version, Guid webId, Guid siteId, Guid docLibId, Guid fileId, bool isFollow)
	{
		if (!apiContext.FlightConfiguration.IsFlightEnabled(ExpFeatureId.DelveFollowingDocs))
		{
			ULS.SendTraceTag(8209282u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveFollowingDocs flight is not active.");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidRequest, "Requested path not found.");
		}
		if (webId == Guid.Empty)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "webId must be provided.");
		}
		if (siteId == Guid.Empty)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "siteId must be provided.");
		}
		if (fileId == Guid.Empty)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "fileId must be provided.");
		}
		return await api.SetDocumentFollowActions(webId, siteId, docLibId, fileId, isFollow).ConfigureAwait(continueOnCapturedContext: false);
	}

	public async Task<object> GetActivityTagSuggestionsAsync(int version, string queryText, int limit)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetActivityTagSuggestions", TaggingUtilities.ReserveTag(8402595u), TaggingUtilities.ReserveTag(8402624u), TaggingUtilities.ReserveTag(8402625u));
		if (queryText == null)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(8402626u), "queryText must be provided.");
			throw new ArgumentNullException("queryText", "queryText must be provided.");
		}
		apiContext.ClientTypeScenario = "ActivityTagSuggestions";
		try
		{
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ActivityTagSuggestion> result = await api.GetActivityTagSuggestions(queryText, limit);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8402627u), TaggingUtilities.ReserveTag(8402628u));
			throw;
		}
	}

	public async Task<HttpResponseMessage> GetDocumentPreviewAsync(int version, string siteId, string webId, string uniqueId, string docId, string token, string listItemId, string index = null, string resolution = null)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetDocumentPreview", TaggingUtilities.ReserveTag(8714434u), TaggingUtilities.ReserveTag(8714435u), TaggingUtilities.ReserveTag(8714436u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			HttpResponseMessage response = await api.GetPreviewAsync(siteId, webId, uniqueId, docId, token, listItemId, index, resolution).ConfigureAwait(continueOnCapturedContext: false);
			HttpStatusCode statusCode = response.StatusCode;
			if (response.IsSuccessStatusCode || statusCode == HttpStatusCode.NotFound || statusCode == HttpStatusCode.NotModified)
			{
				monitor.Success();
			}
			else if (statusCode >= HttpStatusCode.BadRequest && statusCode <= (HttpStatusCode)499)
			{
				monitor.ExpectedFailure(TaggingUtilities.ReserveTag(8714437u), response.ReasonPhrase);
			}
			else
			{
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8714438u), response.ReasonPhrase);
			}
			return response;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8714439u), TaggingUtilities.ReserveTag(8714440u));
			throw;
		}
	}

	public bool RegisterDevice(int version, DeviceRegistrationData deviceData)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveApi-Request-RegisterDevice", TaggingUtilities.ReserveTag(8714441u), TaggingUtilities.ReserveTag(8714442u), TaggingUtilities.ReserveTag(8714443u));
		try
		{
			bool result = api.RegisterDevice(deviceData);
			sPReliabilityMonitor.Success();
			return result;
		}
		catch (Exception e)
		{
			sPReliabilityMonitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8714444u), TaggingUtilities.ReserveTag(8714445u));
			throw;
		}
	}

	public async Task<bool> GetOfficeGraphEnabled(int version)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetOfficeGraphEnabled", TaggingUtilities.ReserveTag(8402629u), TaggingUtilities.ReserveTag(8402630u), TaggingUtilities.ReserveTag(8402631u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			bool isGraphEnabled = await api.GetOfficeGraphEnabled();
			monitor.Success();
			return isGraphEnabled;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8402632u), TaggingUtilities.ReserveTag(8402633u));
			throw;
		}
	}

	public async Task<int> SetOfficeGraphEnabled(int version, bool enabled)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-SetOfficeGraphEnabled", TaggingUtilities.ReserveTag(8402634u), TaggingUtilities.ReserveTag(8402635u), TaggingUtilities.ReserveTag(8402636u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			int result = await api.SetOfficeGraphEnabled(enabled);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8402637u), TaggingUtilities.ReserveTag(8402638u));
			throw;
		}
	}

	public async Task<bool> AddToPersonMru(int version, PersonMru personMru)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-AddToPersonMru", TaggingUtilities.ReserveTag(8402639u), TaggingUtilities.ReserveTag(8402640u), TaggingUtilities.ReserveTag(8402641u));
		if (personMru == null)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(8402642u), "Valid person MRU object must be provided.");
			throw new ArgumentNullException("personMru", "Valid person MRU object must be provided.");
		}
		try
		{
			bool result = await api.AddToPersonMru(personMru.Name, personMru.Email);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8402643u), TaggingUtilities.ReserveTag(8402644u));
			throw;
		}
	}

	public async Task<bool> SetDelveSettingsFlags(int version, int flags)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-SetDelveSettingsFlags", TaggingUtilities.ReserveTag(8402645u), TaggingUtilities.ReserveTag(8402646u), TaggingUtilities.ReserveTag(8402647u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			bool result = await api.SetDelveSettingsFlags(flags);
			monitor.Success();
			return result;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8402648u), TaggingUtilities.ReserveTag(8402649u));
			throw;
		}
	}

	public async Task<HttpResponseMessage> GetPersonProfileImage(int version, string token)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetPersonProfileImage", TaggingUtilities.ReserveTag(8714446u), TaggingUtilities.ReserveTag(8714447u), TaggingUtilities.ReserveTag(8714448u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			HttpResponseMessage response = await api.GetPersonProfileImage(token).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return response;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8714449u), TaggingUtilities.ReserveTag(8714450u));
			throw;
		}
	}

	public async Task<bool> GetHasLegacyBlog(int version, string oneDriveUrl)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetHasLegacyBlog", TaggingUtilities.ReserveTag(8754590u), TaggingUtilities.ReserveTag(8754591u), TaggingUtilities.ReserveTag(8754592u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			bool hasLegacyBlog = await api.GetHasLegacyBlog(oneDriveUrl).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return hasLegacyBlog;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8754593u), TaggingUtilities.ReserveTag(8754594u));
			throw;
		}
	}

	public async Task<object> GetDelveProfileData(int version, string userId, string expand)
	{
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-Request-GetDelveProfileData", TaggingUtilities.ReserveTag(8754595u), TaggingUtilities.ReserveTag(8754624u), TaggingUtilities.ReserveTag(8754625u));
		if (string.IsNullOrEmpty(expand))
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(8754626u), "Invalid Expand profile data parameter value. The value cannot be empty.");
			throw Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.InvalidArgumentException(expand, "expand");
		}
		try
		{
			Microsoft.Office.Server.Search.DelveApi.ProfileDataQueryOptions options = new Microsoft.Office.Server.Search.DelveApi.ProfileDataQueryOptions(expand);
			object profileData = await api.GetDelveProfileData(userId, options).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return profileData;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8754627u), TaggingUtilities.ReserveTag(8754628u));
			throw;
		}
	}

	private void CreateUsageLogData(bool success, Stopwatch stopWatch, int version, string callerName, params KeyValuePair<string, string>[] parameters)
	{
		try
		{
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			dictionary.Add("apiversion", version.ToString(CultureInfo.InvariantCulture));
			dictionary.Add("milliseconds", stopWatch.ElapsedMilliseconds.ToString(CultureInfo.InvariantCulture));
			dictionary.Add("success", success.ToString(CultureInfo.InvariantCulture));
			dictionary.Add("version", apiContext.ClientVersion);
			dictionary.Add("platform", apiContext.ClientPlatform.ToString());
			Dictionary<string, string> dictionary2 = dictionary;
			string value = httpContext.Request.QueryString["ctx"];
			if (!string.IsNullOrEmpty(value))
			{
				dictionary2["ctx"] = value;
			}
			string delveClientType = httpContext.GetDelveClientType();
			if (!string.IsNullOrEmpty(delveClientType))
			{
				dictionary2["clienttype"] = delveClientType;
			}
			if (request.Headers.TryGetValues("X-Delve-SessionId", out var values))
			{
				string value2 = values.FirstOrDefault();
				if (!string.IsNullOrEmpty(value2))
				{
					dictionary2["sessionid"] = value2;
				}
			}
			try
			{
				dictionary2["sitesubscriptionid"] = api.GetSiteSubscriptionId().ToString("D", CultureInfo.InvariantCulture);
			}
			catch (Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException)
			{
			}
			for (int i = 0; i < parameters.Length; i++)
			{
				KeyValuePair<string, string> keyValuePair = parameters[i];
				dictionary2.Add(keyValuePair.Key, keyValuePair.Value);
			}
			string text = JsonConvert.SerializeObject(dictionary2);
			string output = string.Format(CultureInfo.InvariantCulture, "{0}: {1}", new object[2] { callerName, text });
			ULS.SendTraceTag(7386454u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, output);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(7386455u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "CreateusageLogData for {0} failed with exception {1}", callerName, ex2);
		}
	}

	private static void ParseTopAndSkipFromExpandProperty(string[] navigationPropertyString, out int top, out int skip, int defaultTopValue)
	{
		try
		{
			top = ((navigationPropertyString.Length > 1) ? int.Parse(navigationPropertyString[1]) : defaultTopValue);
		}
		catch (FormatException ex)
		{
			throw Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.InvalidArgumentException(navigationPropertyString[1], "expand", ex.Message);
		}
		try
		{
			skip = ((navigationPropertyString.Length > 2) ? int.Parse(navigationPropertyString[2]) : 0);
		}
		catch (FormatException ex2)
		{
			throw Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.InvalidArgumentException(navigationPropertyString[1], "expand", ex2.Message);
		}
	}

	private static void ParseContentItemsExpandProperty(string expand, Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions options)
	{
		ParseExpandProperty(expand, delegate(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty navigationProperty, string[] navigationPropertyString)
		{
			switch (navigationProperty)
			{
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItemTidbit:
				options.AddNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItemTidbit);
				options.AddNavigationProperty(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItemTidbitUser);
				break;
			case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItemTags:
			{
				ParseTopAndSkipFromExpandProperty(navigationPropertyString, out var top, out var skip, 10);
				options.AddNavigationProperty(navigationProperty, top, skip);
				break;
			}
			}
		});
	}

	private static void ParseExpandProperty(string expand, Action<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty, string[]> propertyHandler)
	{
		if (expand == null)
		{
			return;
		}
		List<string> list = (from x in expand.Split(',')
			select x.Trim() into x
			select x.ToLowerInvariant()).ToList();
		foreach (string item in list)
		{
			string[] array = item.Split(':');
			if (array.Any())
			{
				string text = array[0];
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty navigationPropertyFromString = GetNavigationPropertyFromString(text);
				if (navigationPropertyFromString == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.None)
				{
					string message = string.Format(CultureInfo.InvariantCulture, "Invalid property '{0}' found in expand parameter.", new object[1] { text });
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidExpandValue, message);
				}
				propertyHandler(navigationPropertyFromString, array);
			}
		}
	}

	private static Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty GetNavigationPropertyFromString(string expandProperty)
	{
		expandProperty = expandProperty.ToLowerInvariant();
		return expandProperty switch
		{
			"peers" => Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserPeers, 
			"directs" => Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserDirects, 
			"managers" => Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserManagers, 
			"workingwith" => Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserWorkingWith, 
			"commoncolleagues" => Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserCommonColleagues, 
			"relatedpeople" => Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserRelatedPeople, 
			"tidbit" => Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItemTidbit, 
			"tags" => Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserBoardItemTags, 
			"recentactivity" => Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.UserPeopleRecentActivity, 
			_ => Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.NavigationProperty.None, 
		};
	}

	private Microsoft.Office.Server.Search.DelveApi.DataModel.User SafeReturnResult(Microsoft.Office.Server.Search.DelveApi.DataModel.User user)
	{
		if (user == null)
		{
			throw HttpObjectNullException();
		}
		return user;
	}

	private Exception HttpObjectNullException()
	{
		return HttpException(HttpStatusCode.NotFound, "Object is null");
	}

	private Exception HttpException(HttpStatusCode statusCode, string message)
	{
		HttpError error = new HttpError(message);
		HttpResponseMessage response = request.CreateErrorResponse(statusCode, error);
		throw new HttpResponseException(response);
	}

	private static int ParseValueString(string valueString, int defaultValue, string parameterName)
	{
		if (string.IsNullOrEmpty(valueString))
		{
			return defaultValue;
		}
		try
		{
			return int.Parse(valueString);
		}
		catch (FormatException ex)
		{
			throw Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.InvalidArgumentException(valueString, parameterName, ex.Message);
		}
	}

	private static bool ParseBooleanString(string valueString, bool defaultValue, string parameterName)
	{
		if (string.IsNullOrEmpty(valueString))
		{
			return defaultValue;
		}
		try
		{
			return bool.Parse(valueString);
		}
		catch (FormatException ex)
		{
			throw Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.InvalidArgumentException(valueString, parameterName, ex.Message);
		}
	}

	private static T ConvertToVersion<T>(T value, int version) where T : IVersionable<T>
	{
		if (version < 1)
		{
			return value.ToVersion(version);
		}
		return value;
	}

	private static IList<T> ConvertToVersion<T>(IList<T> value, int version) where T : IVersionable<T>
	{
		if (version < 1)
		{
			return value.Select((T x) => x.ToVersion(version)).ToList();
		}
		return value;
	}

	private Task<bool> SendSignal(RequestSignalType requestSignalType, RequestSignal requestSignal = null)
	{
		if (requestSignalType == RequestSignalType.FeedConsumed)
		{
			requestSignal = new RequestSignal();
		}
		requestSignal.Type = requestSignalType;
		return api.SendSignals(new RequestSignal[1] { requestSignal });
	}

	private static List<ulong> ParseAndValidateDocumentIds(string documentIds)
	{
		List<ulong> list = new List<ulong>();
		try
		{
			if (!string.IsNullOrEmpty(documentIds))
			{
				string[] array = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.ConvertQueryStringParameterToArray(documentIds);
				if (array != null)
				{
					list = array.Select(ulong.Parse).ToList();
				}
			}
		}
		catch (FormatException)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "Formatting problem with documentIds parameter.");
		}
		if (list.Count == 0)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "Request contains invalid documentIds.");
		}
		return list;
	}

	private static IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> ParseExcludedItemTypesString(string excludedItemTypesString)
	{
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType>();
		if (string.IsNullOrWhiteSpace(excludedItemTypesString))
		{
			return list;
		}
		string[] array = excludedItemTypesString.Split(',');
		string[] array2 = array;
		foreach (string text in array2)
		{
			try
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType item = (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType)Enum.Parse(typeof(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType), text, ignoreCase: true);
				list.Add(item);
			}
			catch (Exception)
			{
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "Formatting problem with excludeTypes parameter: {0}", text);
			}
		}
		return list;
	}
}
