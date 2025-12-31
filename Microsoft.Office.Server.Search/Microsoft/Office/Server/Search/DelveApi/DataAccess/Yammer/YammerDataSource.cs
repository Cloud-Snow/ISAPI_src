using System.Collections.Generic;
using System.Threading.Tasks;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer;

internal class YammerDataSource
{
	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer.IYammerExecutor yammerExecutor;

	public YammerDataSource(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory factory)
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient = factory.CreateYammerHttpClient();
		yammerExecutor = factory.CreateYammerExecutor(httpClient);
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer.YammerCommentCountResponse> GetYammerCommentCounts(IList<string> urls)
	{
		return yammerExecutor.GetYammerCommentCountsAsync(urls);
	}
}
