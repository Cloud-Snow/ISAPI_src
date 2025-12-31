using System.Threading.Tasks;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal interface ISharePointSearchQueryExecutor
{
	Task<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult> ExecuteQueryAsync(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query);
}
