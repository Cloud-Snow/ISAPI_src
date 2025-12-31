using System.Globalization;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.Query;

internal class SiteSearchQueryPropertiesTemplateBuilder : Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder
{
	public static readonly string UriScheme = "sitesearch";

	private static readonly string[] WhiteListProperties = new string[11]
	{
		"QueryText", "QueryTemplate", "SortList", "StartRow", "RefinementFilters", "Culture", "RankingModelId", "TrimDuplicatesIncludeId", "ReorderingRules", "EnableQueryRules",
		"HiddenConstraints"
	};

	void Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder.CheckPermissions()
	{
		SPWeb web = SPContext.Current.Web;
		if (!web.DoesUserHavePermissions(SPBasePermissions.Open | SPBasePermissions.ViewPages))
		{
			throw new SearchQueryException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Query_NoRightsToCreateQueryPropertiesTemplateFromUrlFormat), new object[1] { web.Url }));
		}
	}

	Microsoft.Office.Server.Search.Query.QueryPropertiesTemplate Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder.BuildTemplate()
	{
		using ResultScriptWebPart resultScriptWebPart = new ResultScriptWebPart();
		using RefinementScriptWebPart refinementScriptWebPart = new RefinementScriptWebPart();
		refinementScriptWebPart.QueryGroupName = QueryGroup.DefaultName;
		resultScriptWebPart.QueryGroupName = QueryGroup.DefaultName;
		ScriptApplicationManager current = ScriptApplicationManager.GetCurrent(null);
		current.RegisterScriptWebPart(resultScriptWebPart);
		current.RegisterScriptWebPart(refinementScriptWebPart);
		resultScriptWebPart.DataProvider.ClientType = "SiteResultsQuery-All";
		KeywordQuery keywordQuery = current.CreateTemplateQuery(QueryGroup.DefaultName);
		QueryProperties properties = keywordQuery.Properties as QueryProperties;
		return new Microsoft.Office.Server.Search.Query.QueryPropertiesTemplate(WhiteListProperties, properties);
	}

	internal static string CreateQueryPropertiesTemplateUrl()
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}://{1}", new object[2]
		{
			UriScheme,
			Microsoft.Office.Server.Search.Query.QueryPropertiesTemplateBuilderFactory.WebRootPseudoHost
		});
	}
}
