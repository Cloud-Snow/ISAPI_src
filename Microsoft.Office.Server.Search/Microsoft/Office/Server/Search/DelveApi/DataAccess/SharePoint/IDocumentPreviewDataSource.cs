using System.Net.Http;
using System.Threading.Tasks;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal interface IDocumentPreviewDataSource
{
	Task<HttpResponseMessage> GetPreviewAsync(string siteId, string webId, string uniqueId, string docId, string metadataToken, uint imageIndex, string resolution);
}
