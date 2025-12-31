using System;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CatalogRedirectPage : UnsecuredLayoutsPageBase
{
	protected override void OnLoad(EventArgs e)
	{
		string text = SPHttpUtility.UrlKeyValueDecode(base.Request.QueryString["Url"]);
		if (string.IsNullOrEmpty(text))
		{
			Send404();
		}
		ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
		ICachedArea cachedArea = null;
		if (managerForContextSite != null && managerForContextSite.ObjectFactory != null)
		{
			cachedArea = managerForContextSite.ObjectFactory.RootArea;
		}
		if (cachedArea == null)
		{
			Send404();
		}
		CachedCatalogInfo cachedCatalogInfo = CatalogUrlRewriter.GetCachedCatalogInfo(cachedArea, text);
		if (cachedCatalogInfo == null)
		{
			Send404();
		}
		string empty = string.Empty;
		using (KeywordQuery keywordQuery = new KeywordQuery(SPContext.Current.Web))
		{
			keywordQuery.QueryText = "path:\"" + text + "\"";
			keywordQuery.SourceId = cachedCatalogInfo.ResultSourceId;
			keywordQuery.SortList.Add("Created", SortDirection.Descending);
			keywordQuery.Timeout = 0;
			keywordQuery.TrimDuplicates = true;
			keywordQuery.SelectProperties.Add("Path");
			SearchExecutor searchExecutor = new SearchExecutor();
			ResultTableCollection resultTableCollection = searchExecutor.ExecuteQuery(keywordQuery);
			if (resultTableCollection.Exists(KnownTableTypes.RelevantResults))
			{
				ResultTable resultTable = resultTableCollection.Filter("TableType", KnownTableTypes.RelevantResults).Single((ResultTable relevantTable) => relevantTable.QueryRuleId == Guid.Empty);
				if (resultTable != null && resultTable.ResultRows.Count >= 1 && resultTable.Table.Columns.Contains("Path"))
				{
					empty = resultTable.Table.Rows[0]["Path"].ToString();
					Context.Response.RedirectPermanent(empty, endResponse: false);
					Context.ApplicationInstance.CompleteRequest();
					return;
				}
			}
		}
		Send404();
	}

	private void Send404()
	{
		base.Response.StatusCode = 404;
		base.Response.Clear();
		base.Response.Flush();
		Context.ApplicationInstance.CompleteRequest();
	}
}
