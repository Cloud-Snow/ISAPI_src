using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Query;

[ClientCallableType(Name = "SearchExecutor", ServerTypeId = "{8D2AC302-DB2F-46FE-9015-872B35F15098}", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchExecutor
{
	private const int MaxAsyncQueries = 5;

	private bool? originalRequestorHasRemoteAPIsPermission;

	private bool OriginalRequestorHasRemoteAPIsPermission
	{
		get
		{
			if (!originalRequestorHasRemoteAPIsPermission.HasValue)
			{
				throw new SPException("Attempted to retrieve OriginalRequestorHasRemoteAPIsPermission from outside of RunWithRemoteAPIsPermission block.");
			}
			return originalRequestorHasRemoteAPIsPermission.Value;
		}
	}

	[ClientCallableMethod(RequiredRight = ResourceRight.None)]
	public SearchExecutor()
	{
	}

	public ResultTableCollection ExecuteQuery(Query query)
	{
		PreExecuteQuery(query);
		ResultTableCollection resultTableCollection = ExecuteQueryInternal(query);
		query.DoPostQueryResultProcessing(resultTableCollection);
		PostExecuteQuery(query, resultTableCollection);
		return resultTableCollection;
	}

	internal Task<ResultTableCollection> ExecuteQueryAsync(Query query)
	{
		WindowsIdentity windowsIdentity = WindowsIdentity.GetCurrent();
		PreExecuteQuery(query);
		Guid correlationId = Guid.NewGuid();
		ULS.SendTraceTag(7082971u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchExecutor::ExecuteQueryAsync - Starting async query with correlationID: {0}", correlationId.ToString());
		return Task.Factory.StartNew(delegate
		{
			ResultTableCollection resultTableCollection = ExecuteQueryTask(query, correlationId, windowsIdentity);
			query.DoPostQueryResultProcessing(resultTableCollection);
			PostExecuteQuery(query, resultTableCollection);
			return resultTableCollection;
		});
	}

	private ResultTableCollection ExecuteQueryInternal(Query query)
	{
		using (new SPMonitoredScope("SearchExecutor.ExecuteQuery"))
		{
			if (query == null)
			{
				throw new ArgumentNullException("query");
			}
			if (query.Id == null)
			{
				query.Id = Guid.NewGuid().ToString();
			}
			if (string.IsNullOrEmpty(query.ClientType))
			{
				query.ClientType = QueryLogClientType.ObjectModel.ToString();
			}
			return query.ExecuteQuery();
		}
	}

	[ClientCallableMethod(ScriptReturnJsonObject = true, Name = "ExecuteQuery", RequiredRight = ResourceRight.None)]
	public ResultTableCollection ExecuteQuery_Client(Query query)
	{
		using (new SPMonitoredScope("SearchExecutor.ExecuteQuery_Client"))
		{
			return RunWithRemoteAPIsPermission(delegate
			{
				if (query == null)
				{
					throw new ArgumentNullException("query");
				}
				if (string.IsNullOrEmpty(query.ClientType))
				{
					query.ClientType = QueryLogClientType.CSOM.ToString();
				}
				return ExecuteQuery(query);
			});
		}
	}

	public Dictionary<string, ResultTableCollection> ExecuteQueries(Dictionary<string, Query> queries, bool handleExceptions = false)
	{
		using (new SPMonitoredScope("SearchExecutor.ExecuteQueries"))
		{
			LogIdentity("SearchExecutor.ExecuteQueries");
			Dictionary<string, ResultTableCollection> dictionary = new Dictionary<string, ResultTableCollection>();
			if (queries.Count == 1)
			{
				KeyValuePair<string, Query> keyValuePair = queries.FirstOrDefault();
				dictionary.Add(keyValuePair.Key, ExecuteQuery(keyValuePair.Value));
				return dictionary;
			}
			WindowsIdentity windowsIdentity = WindowsIdentity.GetCurrent();
			PreExecuteQueries(queries);
			List<string> list = queries.Keys.ToList();
			int num = 0;
			while (num < list.Count)
			{
				Dictionary<string, Task<ResultTableCollection>> dictionary2 = new Dictionary<string, Task<ResultTableCollection>>();
				int num2 = ((num + 5 <= list.Count) ? (num + 5) : list.Count);
				for (int i = num; i < num2; i++)
				{
					string key = list[i];
					Query state = queries[key];
					Guid correlationId = Guid.NewGuid();
					ULS.SendTraceTag(2233794u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchExecutor::ExecuteQueries - Starting ExecuteQueryTask with correlation id {0}", correlationId.ToString());
					Task<ResultTableCollection> value = Task<ResultTableCollection>.Factory.StartNew((object obj) => ExecuteQueryTask((Query)obj, correlationId, windowsIdentity), state);
					dictionary2.Add(key, value);
				}
				try
				{
					Task.WaitAll(dictionary2.Values.ToArray());
					RetrieveQueryResults(dictionary2, dictionary);
				}
				catch (AggregateException ex)
				{
					if (!handleExceptions)
					{
						throw ex.InnerExceptions.FirstOrDefault();
					}
					RetrieveQueryResults(dictionary2, dictionary);
				}
				num = num2;
			}
			ProcessResults(queries, dictionary);
			PostExecuteQueries(queries, dictionary);
			return dictionary;
		}
	}

	private void ProcessResults(Dictionary<string, Query> queries, Dictionary<string, ResultTableCollection> results)
	{
		foreach (string key in queries.Keys)
		{
			Query query = queries[key];
			ResultTableCollection results2 = null;
			if (results.ContainsKey(key))
			{
				results2 = results[key];
			}
			query.DoPostQueryResultProcessing(results2);
		}
	}

	private T RunWithRemoteAPIsPermission<T>(Func<T> f)
	{
		originalRequestorHasRemoteAPIsPermission = SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.UseRemoteAPIs);
		T result;
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.UseRemoteAPIs))
		{
			result = f();
		}
		originalRequestorHasRemoteAPIsPermission = null;
		return result;
	}

	private void PreExecuteQueries(Dictionary<string, Query> queries)
	{
		if (queries.Count == 0)
		{
			return;
		}
		ValidateQueryBatch(queries);
		bool flag = true;
		foreach (Query value in queries.Values)
		{
			if (!value.QueryProperties.ContainsKey("DisableTokenExpansion"))
			{
				flag = false;
				break;
			}
		}
		if (flag)
		{
			return;
		}
		Query query = queries.Values.FirstOrDefault();
		if (query == null)
		{
			return;
		}
		IEnumerable<string> enumerable = ((SearchServiceApplicationProxy)query.QueryProxy).QueryParameterCache.GetQueryParameters((QueryProperties)query.Properties);
		foreach (Query value2 in queries.Values)
		{
			OverlaySafeQueryPropertiesTemplate(value2);
			value2.SetQueryAuditData();
			enumerable = enumerable.Concat(GetQueryParametersFromQueryTemplate(value2));
		}
		SearchTokenExpansionContext contextFromQueryProperties = SearchTokenExpansionContext.GetContextFromQueryProperties(query.QueryProperties);
		Dictionary<string, object> tokenValues = SearchTokenExpansion.GetTokenValues(enumerable, contextFromQueryProperties);
		foreach (Query value3 in queries.Values)
		{
			UpdateQueryProperties((QueryProperties)value3.Properties, tokenValues, contextFromQueryProperties);
		}
	}

	private void PreExecuteQuery(Query query)
	{
		if (query != null)
		{
			OverlaySafeQueryPropertiesTemplate(query);
			query.SetQueryAuditData();
			if (!query.QueryProperties.ContainsKey("DisableTokenExpansion"))
			{
				IEnumerable<string> queryParameters = ((SearchServiceApplicationProxy)query.QueryProxy).QueryParameterCache.GetQueryParameters((QueryProperties)query.Properties);
				queryParameters = queryParameters.Concat(GetQueryParametersFromQueryTemplate(query));
				SearchTokenExpansionContext contextFromQueryProperties = SearchTokenExpansionContext.GetContextFromQueryProperties(query.QueryProperties);
				Dictionary<string, object> tokenValues = SearchTokenExpansion.GetTokenValues(queryParameters, contextFromQueryProperties);
				UpdateQueryProperties((QueryProperties)query.Properties, tokenValues, contextFromQueryProperties);
			}
		}
	}

	private static void UpdateQueryProperties(QueryProperties properties, Dictionary<string, object> tokens, SearchTokenExpansionContext context)
	{
		bool flag = false;
		if (properties.ContainsKey("OverrideExpandedTokens"))
		{
			flag = (bool)properties["OverrideExpandedTokens"];
		}
		foreach (KeyValuePair<string, object> token in tokens)
		{
			if ((!properties.ContainsKey(token.Key) || !flag) && token.Value != null)
			{
				properties[token.Key] = token.Value;
			}
		}
		SearchTokenExpansion.UpdateBoundVariableValues(properties, context);
	}

	private IEnumerable<string> GetQueryParametersFromQueryTemplate(Query query)
	{
		List<string> result = new List<string>();
		if (query == null)
		{
			return result;
		}
		if (!string.IsNullOrEmpty(query.QueryTemplate))
		{
			Dictionary<string, bool> templateParameters = Microsoft.Office.Server.Search.Query.QueryTemplateHelper.GetTemplateParameters(query.QueryTemplate);
			if (templateParameters != null)
			{
				return templateParameters.Keys;
			}
		}
		return result;
	}

	private void ValidateQueryBatch(Dictionary<string, Query> queries)
	{
		ThrowIfMultipleIds(queries.Values.Select((Query query) => (!query.PartitionId.Equals(Guid.Empty)) ? query.PartitionId : SearchObjectOwner.DefaultTenantId).Distinct());
		ThrowIfMultipleIds(queries.Values.Select((Query query) => ((QueryProperties)query.Properties).SiteId).Distinct());
		ThrowIfMultipleIds(queries.Values.Select((Query query) => ((QueryProperties)query.Properties).WebId).Distinct());
		ThrowIfMultipleIds(queries.Values.Select((Query query) => ((SearchServiceApplicationProxy)query.QueryProxy).Id).Distinct());
	}

	private void ThrowIfMultipleIds(IEnumerable<Guid> ids)
	{
		if (ids.Count() > 1)
		{
			throw new NotSupportedException();
		}
	}

	private void OverlaySafeQueryPropertiesTemplate(Query query)
	{
		if (ClientServiceOperationContext.Current == null)
		{
			ULS.SendTraceTag(2484311u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Skipping safe QueryPropertiesTemplate overlay because there is no CSOM context.");
			return;
		}
		if (query.IgnoreSafeQueryPropertiesTemplateUrl)
		{
			if (OriginalRequestorHasRemoteAPIsPermission)
			{
				return;
			}
			ULS.SendTraceTag(2484312u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "The current user does not have the UseRemoteAPIs permission but is trying to execute a query with IgnoreSafeQueryPropertiesTemplateUrl=true.");
			throw new SPException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Query_CannotQueryWithoutRemoteAPIsOrSafeQueryPropertiesTemplateUrl));
		}
		if (OriginalRequestorHasRemoteAPIsPermission)
		{
			ULS.SendTraceTag(2484313u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "The current user has the UseRemoteAPIs permission so skipping safe QueryPropertiesTemplate overlay.");
			return;
		}
		if (!Uri.TryCreate(query.SafeQueryPropertiesTemplateUrl, UriKind.Absolute, out var result))
		{
			throw new SPException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Query_InvalidSafeQueryPropertiesTemplateUrlFormat), new object[2] { "The SafeQueryPropertiesTemplateUrl &quot;{0}&quot; is not a valid URL.", query.SafeQueryPropertiesTemplateUrl }));
		}
		Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder queryPropertiesTemplateBuilder = Microsoft.Office.Server.Search.Query.QueryPropertiesTemplateBuilderFactory.CreateBuilder(result);
		queryPropertiesTemplateBuilder.CheckPermissions();
		Microsoft.Office.Server.Search.Query.QueryPropertiesTemplate queryPropertiesTemplate = queryPropertiesTemplateBuilder.BuildTemplate();
		foreach (string item in queryPropertiesTemplate.Whitelist)
		{
			if (query.QueryProperties.TryGetValue(item, out var value))
			{
				queryPropertiesTemplate.QueryProperties[item] = value;
			}
		}
		ULSTraceLevel level = ULSTraceLevel.Verbose;
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, level))
		{
			ULS.SendTraceTag(2484314u, ULSCat.msoulscat_SEARCH_Query, level, "client-specified QueryProperties:\n{0}", query.QueryProperties.ToString());
			ULS.SendTraceTag(2484315u, ULSCat.msoulscat_SEARCH_Query, level, "overlaid QueryProperties:\n{0}", queryPropertiesTemplate.QueryProperties.ToString());
		}
		query.QueryProperties = queryPropertiesTemplate.QueryProperties;
	}

	private void PostExecuteQueries(Dictionary<string, Query> queries, Dictionary<string, ResultTableCollection> results)
	{
		if (queries.Count == 0)
		{
			return;
		}
		Query query = queries.Values.FirstOrDefault();
		if (query != null)
		{
			IEnumerable<ResultTableCollection> source = results.Values.Where((ResultTableCollection r) => r.QueryParameterTimestamps != null);
			ResultTableCollection resultTableCollection = source.FirstOrDefault();
			if (resultTableCollection != null)
			{
				PostExecuteQuery(query, resultTableCollection);
			}
		}
	}

	private void PostExecuteQuery(Query query, ResultTableCollection result)
	{
		if (query != null && result != null)
		{
			Dictionary<string, string> queryParameterTimestamps = result.QueryParameterTimestamps;
			((SearchServiceApplicationProxy)query.QueryProxy).QueryParameterCache.TriggerRefreshIfNeeded(queryParameterTimestamps);
		}
	}

	private void RetrieveQueryResults(Dictionary<string, Task<ResultTableCollection>> queryTasks, Dictionary<string, ResultTableCollection> results)
	{
		foreach (KeyValuePair<string, Task<ResultTableCollection>> queryTask in queryTasks)
		{
			Task<ResultTableCollection> value = queryTask.Value;
			if (value.Status != TaskStatus.Faulted)
			{
				results.Add(queryTask.Key, value.Result);
				continue;
			}
			Query query = (Query)value.AsyncState;
			string queryId = ((query != null) ? query.Id : string.Empty);
			ResultTableCollection resultTableCollection = new ResultTableCollection();
			resultTableCollection.QueryTerms = new string[1] { (query != null) ? query.QueryText : string.Empty };
			resultTableCollection.QueryId = queryId;
			ResultTableCollection resultTableCollection2 = resultTableCollection;
			if (value.Exception != null)
			{
				resultTableCollection2.QueryErrors = new Dictionary<string, Exception>();
				resultTableCollection2.QueryErrors.Add(queryTask.Key, value.Exception);
			}
			results.Add(queryTask.Key, resultTableCollection2);
		}
	}

	[ClientCallableMethod(ScriptReturnJsonObject = true, Name = "ExecuteQueries", RequiredRight = ResourceRight.None)]
	public Dictionary<string, ResultTableCollection> ExecuteQueries_Client(string[] queryIds, Query[] queries, bool handleExceptions)
	{
		using (new SPMonitoredScope("SearchExecutor.ExecuteQueries_Client"))
		{
			return RunWithRemoteAPIsPermission(delegate
			{
				if (queryIds == null)
				{
					throw new ArgumentNullException("queryIds");
				}
				if (queries == null)
				{
					throw new ArgumentNullException("queries");
				}
				if (queryIds.Length != queries.Length)
				{
					throw new ArgumentException("queryIds");
				}
				Dictionary<string, Query> dictionary = new Dictionary<string, Query>();
				int i = 0;
				for (int num = queryIds.Length; i < num; i++)
				{
					if (queryIds[i] == null)
					{
						throw new ArgumentException("queryIds");
					}
					try
					{
						if (string.IsNullOrEmpty(queries[i].ClientType))
						{
							queries[i].ClientType = QueryLogClientType.CSOM.ToString();
						}
						dictionary.Add(queryIds[i], queries[i]);
					}
					catch (ArgumentException)
					{
						throw new ArgumentException("queryIds");
					}
				}
				return ExecuteQueries(dictionary, handleExceptions);
			});
		}
	}

	[ClientCallableMethod]
	public void RecordPageClick(string pageInfo, string clickType, int blockType, string clickedResultId, int subResultIndex, string immediacySourceId, string immediacyQueryString, string immediacyTitle, string immediacyUrl)
	{
		SPWeb sPWeb = null;
		if (SPContext.Current != null)
		{
			sPWeb = SPContext.Current.Web;
		}
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(sPWeb, "SPContext.Current.Web");
		SPSite site = sPWeb.Site;
		SPServiceContext context = SPServiceContext.GetContext(site);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(context, "SPServiceContext");
		ISearchQueryServiceApplication proxy = SearchServiceApplicationProxy.GetProxy(context);
		if (proxy == null)
		{
			return;
		}
		QueryLogPageClick queryLogPageClick = new QueryLogPageClick();
		string[] array = pageInfo.Split(new char[1] { '_' }, 3, StringSplitOptions.RemoveEmptyEntries);
		queryLogPageClick.PageImpressionId = long.Parse(array[0]);
		queryLogPageClick.PartitionBucket = short.Parse(array[1]);
		queryLogPageClick.BlockType = 0;
		if (blockType >= 0 && blockType < 255)
		{
			queryLogPageClick.BlockType = (byte)blockType;
		}
		queryLogPageClick.ClickType = (QueryLogClickType)Enum.Parse(typeof(QueryLogClickType), clickType);
		if (string.IsNullOrEmpty(clickedResultId))
		{
			queryLogPageClick.ResultPosition = -1;
		}
		else
		{
			string[] array2 = clickedResultId.Split(new char[1] { '_' }, 2, StringSplitOptions.RemoveEmptyEntries);
			queryLogPageClick.ResultPosition = int.Parse(array2[0]);
		}
		queryLogPageClick.ClickTime = DateTime.Now;
		if (subResultIndex > 255)
		{
			queryLogPageClick.SubResultIndex = byte.MaxValue;
		}
		else if (subResultIndex < 0)
		{
			queryLogPageClick.SubResultIndex = 0;
		}
		else
		{
			queryLogPageClick.SubResultIndex = (byte)subResultIndex;
		}
		Guid partitionId = Query.GetPartitionId((SearchServiceApplicationProxy)proxy, site);
		QueryLogImmediacyInfo queryLogImmediacyInfo = null;
		if ((queryLogPageClick.ClickType == QueryLogClickType.Result || queryLogPageClick.ClickType == QueryLogClickType.DeepLink || queryLogPageClick.ClickType == QueryLogClickType.HoverSection || queryLogPageClick.ClickType == QueryLogClickType.ActionFollow || queryLogPageClick.ClickType == QueryLogClickType.ActionEdit || queryLogPageClick.ClickType == QueryLogClickType.ActionSend) && !string.IsNullOrEmpty(immediacyQueryString))
		{
			string name = Thread.CurrentPrincipal.Identity.Name;
			if (!string.IsNullOrEmpty(name))
			{
				queryLogImmediacyInfo = new QueryLogImmediacyInfo();
				Guid result = Guid.Empty;
				if (string.IsNullOrEmpty(immediacySourceId) || !Guid.TryParse(immediacySourceId, out result))
				{
					result = Guid.Parse("8413CD39-2156-4E00-B54D-11EFD9ABDB89");
				}
				int lCID = int.Parse(array[2]);
				queryLogImmediacyInfo.QueryString = immediacyQueryString;
				queryLogImmediacyInfo.Title = immediacyTitle;
				queryLogImmediacyInfo.Url = immediacyUrl;
				queryLogImmediacyInfo.UserName = name;
				queryLogImmediacyInfo.SiteGuid = site.ID;
				queryLogImmediacyInfo.WebGuid = sPWeb.ID;
				queryLogImmediacyInfo.LCID = lCID;
				queryLogImmediacyInfo.TenantId = partitionId;
				queryLogImmediacyInfo.SourceId = result;
			}
		}
		Microsoft.Office.Server.Search.Query.AsynchronousQueryLogger.GetInstance().RecordPageClick(queryLogPageClick, queryLogImmediacyInfo, proxy, partitionId);
	}

	[ClientCallableMethod(ScriptReturnJsonObject = true, Name = "ExportPopularQueries")]
	public List<PopularQuery> ExportPopularQueries(SPWeb web, Guid sourceId)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPServiceContext context = SPServiceContext.GetContext(web.Site);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(context, "SPServiceContext");
		SearchServiceApplicationProxy searchServiceApplicationProxy = (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(context);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(searchServiceApplicationProxy, "SearchServiceApplicationProxy");
		using (new SPServiceContextScope(context))
		{
			SearchObjectOwner searchObjectOwner = new SearchObjectOwner(SearchObjectLevel.SPWeb, web);
			FederationManager federationManager = new FederationManager(searchServiceApplicationProxy);
			SearchObjectFilter searchObjectFilter = new SearchObjectFilter(searchObjectOwner);
			searchObjectFilter.IncludeHigherLevel = true;
			IEnumerable<Source> source = federationManager.ListSources(searchObjectFilter, includeInactive: false);
			Source source2 = source.Where((Source src) => src.Id == sourceId).FirstOrDefault();
			if (source2 == null)
			{
				throw new InvalidOperationException("Source is not available or doesn't exist");
			}
			List<PopularQuery> list = new List<PopularQuery>();
			int num = 3;
			while (num > 0 && !GetLocalPopularQueries(searchServiceApplicationProxy, searchObjectOwner, source2, list))
			{
				num--;
				Thread.Sleep(5000);
			}
			if (num == 0)
			{
				return null;
			}
			return list;
		}
	}

	private static bool GetLocalPopularQueries(SearchServiceApplicationProxy searchProxy, SearchObjectOwner webOwner, Source source, List<PopularQuery> popularQueries)
	{
		popularQueries.Clear();
		DateTime timeStamp = DateTime.MinValue;
		int num = 10000;
		int num2 = 0;
		while (true)
		{
			PopularQueriesExportResults popularQueries2 = searchProxy.GetPopularQueries(num2, num, webOwner, source.GetSourceRecord(), timeStamp);
			if (popularQueries2 == null)
			{
				return false;
			}
			foreach (PopularQuery popularQuery in popularQueries2.PopularQueries)
			{
				popularQueries.Add(popularQuery);
			}
			if (popularQueries2.LastBucket || popularQueries2.PopularQueries.Count() == 0)
			{
				break;
			}
			timeStamp = popularQueries2.TimeStamp;
			num2 += num;
		}
		return true;
	}

	private ResultTableCollection ExecuteQueryTask(Query query, Guid correlationId, WindowsIdentity windowsIdentity)
	{
		WindowsImpersonationContext windowsImpersonationContext = null;
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		Guid guid = ULS.CorrelationGet();
		ULS.CorrelationStart(correlationId);
		ULS.SendTraceTag(6157898u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchExecutor::ExecuteQueryTask - Starting query task for parent correlation id {0}", guid.ToString());
		try
		{
			if (!Thread.CurrentPrincipal.Identity.IsAuthenticated)
			{
				if (windowsIdentity != null)
				{
					windowsImpersonationContext = windowsIdentity.Impersonate();
				}
				else
				{
					ULS.SendTraceTag(2426443u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchExecutor::ExecuteQueryTask - System.Threading.Thread.CurrentPrincipal.Identity.IsAuthenticated is false and windowsIdentity received is null. Current windows identity is {0}", (WindowsIdentity.GetCurrent() == null) ? string.Empty : WindowsIdentity.GetCurrent().Name);
				}
			}
			LogIdentity("SearchExecutor.ExecuteQueryTask");
			return ExecuteQueryInternal(query);
		}
		finally
		{
			if (windowsImpersonationContext != null)
			{
				windowsImpersonationContext.Undo();
				windowsImpersonationContext = null;
			}
			ULS.CorrelationEnd();
			stopwatch.Stop();
			ULS.SendTraceTag(6157899u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchExecutor::ExecuteQueryTask - Completed query task with correlation id: {0}, task time: {1} ms", correlationId.ToString(), stopwatch.ElapsedMilliseconds);
		}
	}

	private static void LogIdentity(string location)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx))
		{
			ULS.SendTraceTag(2426444u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx, "In {0}, CurrentPrincipal = {1}, WindowsIdentity.GetCurrent = {2}, ExecutionContext.IsFlowSuppressed() = {3}, SecurityContext.IsFlowSuppressed() = {4}, SecurityContext.IsWindowsIdentityFlowSuppressed() = {5}", location, Thread.CurrentPrincipal.Identity.Name, WindowsIdentity.GetCurrent().Name, ExecutionContext.IsFlowSuppressed(), SecurityContext.IsFlowSuppressed(), SecurityContext.IsWindowsIdentityFlowSuppressed());
		}
	}
}
