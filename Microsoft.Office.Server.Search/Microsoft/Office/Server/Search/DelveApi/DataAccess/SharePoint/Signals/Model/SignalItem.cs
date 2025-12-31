namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model;

internal sealed class SignalItem : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.JsonConvertibleWithId
{
	public SignalItem(string id)
	{
		base.Id = id;
	}
}
