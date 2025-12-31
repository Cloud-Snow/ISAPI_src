using System;
using System.Globalization;
using System.ServiceModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.Query.Rules;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Administration;

internal static class ReportsAndDataSearchUtility
{
	internal delegate void ResultsWebPageFileUpdateOperationDelegate(SPFile pageFile);

	private const string ReportsAndDataRuleIdPropertyName = "__SearchReportsAndDataRuleId";

	private const string PublishingWebPagesListIdWebPropertyName = "__PagesListId";

	private const string ReportAndDataResultsPageFileName = "reportsanddataresults.aspx";

	private static readonly int RowLimitReportAndDataIntentsDefault = 2;

	public static readonly int RowLimitReportAndDataResultsDefault = 50;

	internal static SearchServiceApplicationProxy GetSearchServiceApplicationProxy(SPSite site)
	{
		SearchServiceApplicationProxy result = null;
		try
		{
			result = SearchServiceApplicationProxy.GetProxy(SPServiceContext.GetContext(site)) as SearchServiceApplicationProxy;
		}
		catch (SearchServiceNotFoundException ex)
		{
			ULS.SendTraceTag(2114889u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportsAndDataSearchUtility GetSearchServiceApplicationProxy could not find search service app proxy due to exception: {0}. Stacktrace: {1}.", ex.Message, ex.StackTrace);
		}
		return result;
	}

	internal static void ProvisionReportsAndDataRule(SPWeb web, SearchServiceApplicationProxy searchAppProxy)
	{
		QueryRuleCollection queryRules = GetQueryRules(web, searchAppProxy);
		Source localSharePointSource = GetLocalSharePointSource(web, searchAppProxy);
		RemoveExistingReportsAndDataRule(web, queryRules);
		ProvisionReportsAndDataRuleCore(web, queryRules, localSharePointSource);
	}

	internal static QueryRule GetExistingReportsAndDataRule(SPWeb web, QueryRuleCollection queryRules)
	{
		QueryRule queryRule = null;
		Guid result = Guid.Empty;
		object property = web.GetProperty("__SearchReportsAndDataRuleId");
		if (property != null)
		{
			string text = property as string;
			if (Guid.TryParse(text, out result) && queryRules.Contains(result))
			{
				queryRule = queryRules[result];
			}
			if (queryRule == null)
			{
				ULS.SendTraceTag(2114890u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportsAndDataSearchUtility: No existing reports and data rule with id {0}.", text);
			}
		}
		return queryRule;
	}

	internal static QueryRuleCollection GetQueryRules(SPWeb web, SearchServiceApplicationProxy searchAppProxy)
	{
		if (searchAppProxy == null)
		{
			throw new ArgumentNullException("searchAppProxy");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SearchObjectFilter searchObjectFilter = GetSearchObjectFilter(web);
		QueryRuleManager queryRuleManager = new QueryRuleManager(searchAppProxy);
		return queryRuleManager.GetQueryRules(searchObjectFilter);
	}

	internal static Source GetLocalSharePointSource(SPWeb web, SearchServiceApplicationProxy searchAppProxy)
	{
		if (searchAppProxy == null)
		{
			throw new ArgumentNullException("searchAppProxy");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		FederationManager federationManager = new FederationManager(searchAppProxy);
		SearchObjectOwner owner = new SearchObjectOwner(SearchObjectLevel.SPWeb, web);
		return federationManager.GetSource(new Guid("8413CD39-2156-4E00-B54D-11EFD9ABDB89"), owner);
	}

	private static SearchObjectFilter GetSearchObjectFilter(SPWeb web)
	{
		SearchObjectOwner owner = new SearchObjectOwner(SearchObjectLevel.SPWeb, web);
		SearchObjectFilter searchObjectFilter = new SearchObjectFilter(owner);
		searchObjectFilter.IncludeHigherLevel = false;
		return searchObjectFilter;
	}

	private static void ProvisionReportsAndDataRuleCore(SPWeb web, QueryRuleCollection queryRules, Source localSharePointSource)
	{
		ULS.SendTraceTag(2114891u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportsAndDataSearchUtility ProvisionReportsAndDataRule: Creating new report and data rule.");
		QueryRule queryRule = queryRules.CreateQueryRule(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QueryRule_ReportsAndData), null, null, active: false);
		KeywordCondition keywordCondition = queryRule.QueryConditions.CreateKeywordCondition(new string[1] { "tempterm" }, createdWithSimpleUI: false);
		keywordCondition.ResourceStringName = "ReportsAndDataQueryConditionKeywords";
		keywordCondition.SubjectTermsOrigin = BoundVariableOrigin.Remainder;
		keywordCondition.MatchingOptions = MatchingOptions.ProperPrefix | MatchingOptions.ProperSuffix;
		queryRule.CreateSourceContextCondition(localSharePointSource);
		CreateResultBlockAction createResultBlockAction = (CreateResultBlockAction)queryRule.CreateQueryAction(QueryActionType.CreateResultBlock);
		createResultBlockAction.ResultTitle.ResourceStringName = "ReportsAndDataResultTitle";
		createResultBlockAction.ResultTitleUrl = string.Format(CultureInfo.InvariantCulture, "{0}?k={{{1}}}", new object[2] { "reportsanddataresults.aspx", "subjectTerms" });
		createResultBlockAction.GroupTemplateId = "~sitecollection/_catalogs/masterpage/Display Templates/Search/Group_Default.js";
		createResultBlockAction.QueryTransform.QueryTemplate = string.Format(CultureInfo.InvariantCulture, "{{{0}}}", new object[1] { "subjectTerms" });
		createResultBlockAction.QueryTransform.SourceId = new Guid(Source.LocalSharePointReportsAndDataSourceGuid);
		QueryTransformProperties queryTransformProperties = new QueryTransformProperties();
		queryTransformProperties["RowLimit"] = RowLimitReportAndDataIntentsDefault;
		queryTransformProperties["HighConfidenceSplit"] = Convert.ToInt32((double)RowLimitReportAndDataIntentsDefault / (double)RowLimitReportAndDataResultsDefault * 100.0);
		createResultBlockAction.QueryTransform.OverrideProperties = queryTransformProperties;
		queryRule.IsSystem = true;
		queryRule.Update(queryRule.IsSystem);
		ULS.SendTraceTag(2114892u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportsAndDataSearchUtility ProvisionReportsAndDataRule: successfully created new report and data rule with id {0}.", queryRule.Id.ToString());
		web.SetProperty("__SearchReportsAndDataRuleId", queryRule.Id.ToString());
		web.Update();
		ULS.SendTraceTag(2114893u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportsAndDataSearchUtility ProvisionReportsAndDataRule: successfully stored report and data rule id {0} in web properties.", queryRule.Id.ToString());
	}

	internal static void RemoveExistingReportsAndDataRule(SPWeb web, QueryRuleCollection queryRules)
	{
		QueryRule existingReportsAndDataRule = GetExistingReportsAndDataRule(web, queryRules);
		if (existingReportsAndDataRule != null)
		{
			queryRules.RemoveQueryRule(existingReportsAndDataRule, removeReadOnly: true);
			ULS.SendTraceTag(2114894u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportsAndDataSearchUtility: Removed previously existing report and data rule with id {0}.", existingReportsAndDataRule.ToString());
		}
	}

	internal static void AddWorkItemToProvisionReportsAndDataRule(SPWeb web)
	{
		web.Site.AddWorkItem(Guid.Empty, DateTime.Now.ToUniversalTime(), Microsoft.Office.Server.Search.Administration.ReportAndDataQueryRuleProvisionerJobDefinition.ReportAndDataQueryRuleProvisionerWorkItemGuid, web.ID, web.Site.ID, 1, fSetWebId: false, Guid.Empty, Guid.Empty, web.CurrentUser.ID, null, null, Guid.Empty);
	}

	internal static void EnsureReportAndDataQueryRuleProvisioner(SPWebApplication webApp)
	{
		Microsoft.Office.Server.Search.Administration.ReportAndDataQueryRuleProvisionerJobDefinition value = webApp.JobDefinitions.GetValue<Microsoft.Office.Server.Search.Administration.ReportAndDataQueryRuleProvisionerJobDefinition>(Microsoft.Office.Server.Search.Administration.ReportAndDataQueryRuleProvisionerJobDefinition.DefaultTimerJobName);
		if (value == null)
		{
			value = webApp.JobDefinitions.GetValue<Microsoft.Office.Server.Search.Administration.ReportAndDataQueryRuleProvisionerJobDefinition>(Microsoft.Office.Server.Search.Administration.ReportAndDataQueryRuleProvisionerJobDefinition.ReportAndDataQueryRuleProvisionerWorkItemGuid.ToString());
		}
		if (value == null)
		{
			ULS.SendTraceTag(2114895u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportsAndDataSearchUtility - EnsureReportAndDataQueryRuleProvisioner: creating new job definition.");
			Microsoft.Office.Server.Search.Administration.ReportAndDataQueryRuleProvisionerJobDefinition reportAndDataQueryRuleProvisionerJobDefinition = new Microsoft.Office.Server.Search.Administration.ReportAndDataQueryRuleProvisionerJobDefinition(webApp);
			reportAndDataQueryRuleProvisionerJobDefinition.Schedule = new SPDailySchedule();
			reportAndDataQueryRuleProvisionerJobDefinition.Update();
			ULS.SendTraceTag(2114896u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportsAndDataSearchUtility - EnsureReportAndDataQueryRuleProvisioner: new job definition created.");
		}
		else
		{
			ULS.SendTraceTag(2114897u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportsAndDataSearchUtility - EnsureReportAndDataQueryRuleProvisioner: found existing job definition.");
		}
	}

	internal static bool IsExceptionRecoverable(Exception ex)
	{
		if (!(ex is SearchServiceNotFoundException) && !(ex is TimeoutException) && !(ex is SPEndpointAddressNotFoundException))
		{
			return ex is EndpointNotFoundException;
		}
		return true;
	}

	internal static SPFile GetResultsWebPageFile(SPWeb web)
	{
		SPFile result = null;
		Guid result2 = Guid.Empty;
		if (web.AllProperties.ContainsKey("__PagesListId") && Guid.TryParse(web.AllProperties["__PagesListId"] as string, out result2))
		{
			SPList sPList = web.Lists[result2];
			if (sPList != null)
			{
				result = web.GetFile(SPUrlUtility.CombineUrl(sPList.RootFolder.ServerRelativeUrl, "reportsanddataresults.aspx"));
			}
		}
		else
		{
			string baseUrlPath = SPUrlUtility.CombineUrl(web.Url, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.List_Pages_UrlName));
			result = web.GetFile(SPUrlUtility.CombineUrl(baseUrlPath, "reportsanddataresults.aspx"));
		}
		return result;
	}

	internal static void PerformResultsWebPageFileUpdateOperation(SPWeb web, ResultsWebPageFileUpdateOperationDelegate operation, string loggingPrefix, string operationDescription)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (operation == null)
		{
			throw new ArgumentNullException("operation");
		}
		try
		{
			SPFile resultsWebPageFile = GetResultsWebPageFile(web);
			if (resultsWebPageFile == null || !resultsWebPageFile.Exists)
			{
				ULS.SendTraceTag(2373778u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "ReportsAndDataSearchUtility {0}: Cannot {1} for page because it is not found on the web.", loggingPrefix, operationDescription);
				return;
			}
			if (resultsWebPageFile.CheckOutType != SPFile.SPCheckOutType.None)
			{
				ULS.SendTraceTag(2373779u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "ReportsAndDataSearchUtility {0}: Cannot {1} for page because it is checked out to {2}.", loggingPrefix, operationDescription, (resultsWebPageFile.CheckedOutByUser != null) ? resultsWebPageFile.CheckedOutByUser.LoginName : "user");
				return;
			}
			if (resultsWebPageFile.Item.ParentList.ForceCheckout)
			{
				resultsWebPageFile.CheckOut();
			}
			operation(resultsWebPageFile);
			if (resultsWebPageFile.Item.ParentList.ForceCheckout && resultsWebPageFile.CheckOutType != SPFile.SPCheckOutType.None)
			{
				resultsWebPageFile.CheckIn(string.Empty, SPCheckinType.MajorCheckIn);
			}
			if (resultsWebPageFile.Item.ParentList.EnableModeration)
			{
				resultsWebPageFile.Approve(string.Empty);
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(2373780u, ULSCat.msoulscat_SEARCH_Featurization, ex, "ReportsAndDataSearchUtility {0}: Failed to {1} for page due to \n{2}, proceed without blocking spweb upgrade.\n Stacktrace: {3}.", loggingPrefix, operationDescription, ex.Message, ex.StackTrace);
		}
	}
}
