using System.Threading.Tasks;
using Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz;

internal interface IDocVizDataSource
{
	Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview> GetDocVizPreview(string[] docvizData);
}
