using System;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint.Client.Search.Administration;
using Microsoft.SharePoint.Client.Search.ContentPush;
using Microsoft.SharePoint.Client.Search.Portability;

namespace Microsoft.SharePoint.Client.Search.Query;

public class ScriptTypeFactory : IScriptTypeFactory
{
	public IFromJson CreateObjectFromScriptType(string scriptType, ClientRuntimeContext context)
	{
		if (scriptType == null)
		{
			throw new ArgumentNullException("scriptType");
		}
		return scriptType switch
		{
			"Microsoft.SharePoint.Client.Search.ContentPush.CertificateService" => new CertificateService(context, null), 
			"Microsoft.SharePoint.Client.Search.Query.StringCollection" => new StringCollection(context, null), 
			"Microsoft.SharePoint.Client.Search.Administration.DocumentCrawlLog" => new DocumentCrawlLog(context, (ObjectPath)null), 
			"Microsoft.SharePoint.Client.Search.Query.KeywordQuery" => new KeywordQuery(context, null), 
			"Microsoft.SharePoint.Client.Search.Query.KeywordQueryProperties" => new KeywordQueryProperties(context, null), 
			"Microsoft.SharePoint.Client.Search.ContentPush.PushTenantManager" => new PushTenantManager(context, null), 
			"Microsoft.SharePoint.Client.Search.ContentPush.PushTenantServiceInfo" => new PushTenantServiceInfo(context, null), 
			"Microsoft.SharePoint.Client.Search.Query.Query" => new Query(context, null), 
			"Microsoft.SharePoint.Client.Search.Query.QueryPersonalizationData" => new QueryPersonalizationData(context, (ObjectPath)null), 
			"Microsoft.SharePoint.Client.Search.Query.RankingLabeling" => new RankingLabeling(context, null), 
			"Microsoft.SharePoint.Client.Search.Query.ReorderingRuleCollection" => new ReorderingRuleCollection(context, null), 
			"Microsoft.SharePoint.Client.Search.Portability.SearchConfigurationPortability" => new SearchConfigurationPortability(context, null), 
			"Microsoft.SharePoint.Client.Search.Query.SearchExecutor" => new SearchExecutor(context, null), 
			"Microsoft.SharePoint.Client.Search.Administration.SearchObjectOwner" => new SearchObjectOwner(context, null), 
			"Microsoft.SharePoint.Client.Search.Query.SortCollection" => new SortCollection(context, null), 
			"Microsoft.Office.Server.Search.WebControls.ControlMessage" => new ControlMessage(), 
			"Microsoft.SharePoint.Client.Search.Query.PersonalResultSuggestion" => new PersonalResultSuggestion(), 
			"Microsoft.SharePoint.Client.Search.Query.PopularQuery" => new PopularQuery(), 
			"Microsoft.SharePoint.Client.Search.Query.QueryAutoCompletion" => new QueryAutoCompletion(), 
			"Microsoft.SharePoint.Client.Search.Query.QueryAutoCompletionMatch" => new QueryAutoCompletionMatch(), 
			"Microsoft.SharePoint.Client.Search.Query.QueryAutoCompletionResults" => new QueryAutoCompletionResults(), 
			"Microsoft.SharePoint.Client.Search.Query.QueryPropertyValue" => new QueryPropertyValue(), 
			"Microsoft.SharePoint.Client.Search.Query.QuerySuggestionQuery" => new QuerySuggestionQuery(), 
			"Microsoft.SharePoint.Client.Search.Query.QuerySuggestionRange" => new QuerySuggestionRange(), 
			"Microsoft.SharePoint.Client.Search.Query.QuerySuggestionResults" => new QuerySuggestionResults(), 
			"Microsoft.SharePoint.Client.Search.Query.ReorderingRule" => new ReorderingRule(), 
			"Microsoft.SharePoint.Client.Search.Query.ResultTable" => new ResultTable(), 
			"Microsoft.SharePoint.Client.Search.Query.ResultTableCollection" => new ResultTableCollection(), 
			"Microsoft.SharePoint.Client.Search.Query.Sort" => new Sort(), 
			_ => null, 
		};
	}
}
