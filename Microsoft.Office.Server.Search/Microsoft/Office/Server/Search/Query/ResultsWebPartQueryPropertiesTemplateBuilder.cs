using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Linq;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.Query;

internal class ResultsWebPartQueryPropertiesTemplateBuilder : Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder
{
	private Uri webPartUri;

	private static readonly string GroupNameQueryStringKey = "groupname";

	public static readonly string UriScheme = "querygroup";

	private static readonly string[] WhitelistProperties = new string[17]
	{
		"QueryText", "SortList", "StartRow", "RefinementFilters", "Culture", "RankingModelId", "TrimDuplicatesIncludeId", "ReorderingRules", "EnableQueryRules", "HiddenConstraints",
		"ListId", "ListItemId", "TermId", "TermSetId", "TermStoreId", "ResultsUrl", "Refiners"
	};

	public ResultsWebPartQueryPropertiesTemplateBuilder(Uri webPartUri)
	{
		this.webPartUri = webPartUri;
	}

	void Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder.CheckPermissions()
	{
		SPWeb web = SPContext.Current.Web;
		SPListItem listItem = web.GetListItem(web.Url + webPartUri.AbsolutePath);
		if (listItem == null || !listItem.DoesUserHavePermissions(SPBasePermissions.ViewPages))
		{
			throw new SPException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Query_NoRightsToCreateQueryPropertiesTemplateFromUrlFormat), new object[1] { webPartUri.ToString() }));
		}
	}

	Microsoft.Office.Server.Search.Query.QueryPropertiesTemplate Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder.BuildTemplate()
	{
		string fullOrRelativeUrl = webPartUri.AbsolutePath.TrimStart('/');
		NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(webPartUri.Query);
		string queryGroupName = nameValueCollection[GroupNameQueryStringKey];
		SPLimitedWebPartManager limitedWebPartManager = SPContext.Current.Web.GetLimitedWebPartManager(fullOrRelativeUrl, PersonalizationScope.Shared);
		IEnumerable<DisplayScriptWebPart> enumerable = from wp in limitedWebPartManager.WebParts.OfType<DisplayScriptWebPart>()
			where string.Compare(wp.QueryGroupName, queryGroupName, StringComparison.Ordinal) == 0
			select wp;
		ScriptApplicationManager current = ScriptApplicationManager.GetCurrent(null);
		foreach (DisplayScriptWebPart item in enumerable)
		{
			current.RegisterScriptWebPart(item);
		}
		KeywordQuery keywordQuery = current.CreateTemplateQuery(queryGroupName);
		QueryProperties properties = keywordQuery.Properties as QueryProperties;
		return new Microsoft.Office.Server.Search.Query.QueryPropertiesTemplate(WhitelistProperties, properties);
	}

	public static string CreateQueryPropertiesTemplateUrl(ResultScriptWebPart webPart)
	{
		if (webPart == null)
		{
			throw new ArgumentNullException("webPart");
		}
		return string.Format(CultureInfo.InvariantCulture, "{0}://{1}/{2}?{3}={4}", UriScheme, Microsoft.Office.Server.Search.Query.QueryPropertiesTemplateBuilderFactory.WebRootPseudoHost, SPContext.Current.ListItem.Url, GroupNameQueryStringKey, SPHttpUtility.UrlKeyValueEncode(webPart.QueryGroupName));
	}
}
