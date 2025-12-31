using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchAdapter : Control, IFormDelegateControlSource
{
	private const string pathPropName = "Path";

	private const string listItemIDPropName = "ListItemID";

	private const string inplaceSearchQuery = "InplaceSearchQuery";

	private const string inplaceFullListSearch = "InplaceFullListSearch";

	private const string searchAdapterBoostrapScriptName = "SearchAdapterBootstrap";

	private const string searchRegistrationScriptNamePrefix = "listSearchRegistrationScript_";

	private const string searchPage = "OSSSearchResults.aspx";

	private const string searchClientType = "InplaceListSearch";

	private const int MinimumSiteCollectionVersionToShowInlineSearchBox = 15;

	private static bool? prerequisitesPresent;

	private static bool ShouldShowSearchBox(SPSite site)
	{
		bool flag = true;
		if (!prerequisitesPresent.HasValue)
		{
			try
			{
				string value = SPUtility.MakeBrowserCacheSafeScriptResourceUrl("ProfileBrowserScriptRes.resx");
				prerequisitesPresent = !string.IsNullOrWhiteSpace(value);
			}
			catch (SPException)
			{
				prerequisitesPresent = false;
			}
		}
		return site != null && site.CompatibilityLevel >= 15 && prerequisitesPresent.Value;
	}

	private static void RegisterRequiredStartupScripts(XsltListViewWebPart xlvwp)
	{
		Page page = xlvwp.Page;
		if (page != null)
		{
			ScriptLink.RegisterOnDemand(page, "sp.ui.listsearchbox.js", localizable: false);
			ScriptLink.RegisterScriptAfterUI(page, "sp.ui.listsearchboxbootstrap.js", localizable: false);
		}
	}

	public static string[] GetSearchResults(SPList list, string query)
	{
		List<string> list2 = new List<string>();
		SPWeb parentWeb = list.ParentWeb;
		string text = (parentWeb.IsAppWeb ? parentWeb.NonHostHeaderUrl : parentWeb.Url);
		string text2 = string.Format(CultureInfo.InvariantCulture, "{0}/{1}", new object[2]
		{
			text,
			list.RootFolder.Url
		});
		KeywordQuery keywordQuery = new KeywordQuery(list.ParentWeb.Site);
		keywordQuery.ClientType = "InplaceListSearch";
		keywordQuery.QueryText = query;
		keywordQuery.RowLimit = 500;
		keywordQuery.TrimDuplicates = false;
		keywordQuery.ProcessBestBets = false;
		keywordQuery.BypassResultTypes = true;
		keywordQuery.EnableInterleaving = false;
		keywordQuery.EnableQueryRules = false;
		keywordQuery.QueryText = string.Format(CultureInfo.InvariantCulture, "path:\"{0}\" AND {1}", new object[2] { text2, query });
		keywordQuery.ResultTypes = ResultType.RelevantResults;
		keywordQuery.SelectProperties.Add("Path");
		keywordQuery.SelectProperties.Add("ListItemID");
		ResultTableCollection resultTableCollection = keywordQuery.Execute();
		ResultTable resultTable = resultTableCollection[ResultType.RelevantResults];
		int rowCount = resultTable.RowCount;
		if (rowCount > 0)
		{
			foreach (DataRow resultRow in resultTable.ResultRows)
			{
				string text3 = resultRow["ListItemID"] as string;
				if (!string.IsNullOrEmpty(text3))
				{
					list2.Add(text3);
				}
			}
		}
		string[] array = new string[list2.Count];
		list2.CopyTo(array);
		return array;
	}

	private static string SearchForIds()
	{
		string result = null;
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "InplaceSearchQuery");
		if (!string.IsNullOrEmpty(value))
		{
			string[] array = null;
			try
			{
				array = GetSearchResults(SPContext.Current.List, value);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(889242u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "Exception while trying to retrieve results from the Search service: " + ex.ToString());
			}
			result = ((array == null || array.Length <= 0) ? SPInlineSearch.NoResults : string.Join(",", array));
		}
		return result;
	}

	private static void DetermineIfUpscoped(SPDataSourceView dsView)
	{
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "InplaceFullListSearch");
		if (string.Equals(value, "true", StringComparison.OrdinalIgnoreCase))
		{
			dsView.SelectParametersDictionary[SPInlineSearch.IsUpscoped] = "true";
		}
	}

	private void LogSearchBoxDisplaySLAPI()
	{
		try
		{
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			dictionary.Add("WebTemplate", SPContext.Current.Web.WebTemplate);
			dictionary.Add("PageTemplate", "ListSearchBox");
			SPSimpleUsageEventLog.WriteLog("QueryBoxDisplay", dictionary);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4293709u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "SLAPI::QueryBoxDisplay--Exception: {0}", ex.ToString());
		}
	}

	void IFormDelegateControlSource.OnFormInit(object objOfInterest)
	{
		if (!(objOfInterest is KeyValuePair<object, object> keyValuePair))
		{
			return;
		}
		XsltListViewWebPart xsltListViewWebPart = keyValuePair.Key as XsltListViewWebPart;
		SPSite sPSite = keyValuePair.Value as SPSite;
		if (xsltListViewWebPart != null && sPSite != null && ShouldShowSearchBox(sPSite))
		{
			string qualifier = xsltListViewWebPart.Qualifier;
			if (!string.IsNullOrEmpty(qualifier))
			{
				RegisterRequiredStartupScripts(xsltListViewWebPart);
				SPPageContentManager.RegisterStartupScript(xsltListViewWebPart.Page, typeof(SearchAdapter), "SearchAdapterBootstrap", "var g_listSearchBoxInfo = [];");
				SPPageContentManager.RegisterStartupScript(xsltListViewWebPart.Page, typeof(SearchAdapter), "listSearchRegistrationScript_" + qualifier, string.Format(CultureInfo.InvariantCulture, "\r\n                                                        var listSearchBox{0}_initialParameters = new Object();\r\n                                                        listSearchBox{0}_initialParameters.wpq = \"{0}\";\r\n                                                        listSearchBox{0}_initialParameters.searchBoxConstructor=null;\r\n                                                        listSearchBox{0}_initialParameters.sodKey=null;\r\n                                                        listSearchBox{0}_initialParameters.sodFunc=null;\r\n                                                        listSearchBox{0}_initialParameters.loadInProgress=false;\r\n                                                        listSearchBox{0}_initialParameters.fullSearchSiteUrl=\"{1}\";\r\n                                                        g_listSearchBoxInfo.push(listSearchBox{0}_initialParameters);\r\n                                                        ", new object[2]
				{
					qualifier,
					SPContext.Current.Web.Url
				}));
			}
			LogSearchBoxDisplaySLAPI();
		}
	}

	void IFormDelegateControlSource.OnFormSave(object objOfInterest)
	{
		if (objOfInterest is SPDataSourceView sPDataSourceView)
		{
			string value = SearchForIds();
			if (!string.IsNullOrEmpty(value))
			{
				sPDataSourceView.SelectParametersDictionary[SPInlineSearch.SearchIDsParameter] = value;
				DetermineIfUpscoped(sPDataSourceView);
			}
		}
	}
}
