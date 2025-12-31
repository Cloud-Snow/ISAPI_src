using System.Collections.Generic;
using System.Threading.Tasks;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer;

internal interface IYammerExecutor
{
	Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer.YammerCommentCountResponse> GetYammerCommentCountsAsync(IList<string> urls);
}
