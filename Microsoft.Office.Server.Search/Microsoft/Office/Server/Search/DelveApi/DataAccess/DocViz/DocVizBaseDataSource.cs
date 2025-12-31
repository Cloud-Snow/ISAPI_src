using System.Net.Http;
using System.Threading.Tasks;
using Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz;

internal abstract class DocVizBaseDataSource : Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz.IDocVizDataSource
{
	protected abstract Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview> GetImage(HttpRequestMessage outgoingRequestMessage);

	protected abstract string ConstructDocVizRequestUrl(string index, string resolution, string[] queryParameters, string clientType);

	public abstract Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview> GetDocVizPreview(string[] docvizData);
}
