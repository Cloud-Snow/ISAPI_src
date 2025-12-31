using System.Threading.Tasks;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Signals;

internal interface ISignalStore
{
	Task<bool> PostSignalsAsync(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal[] signal);
}
