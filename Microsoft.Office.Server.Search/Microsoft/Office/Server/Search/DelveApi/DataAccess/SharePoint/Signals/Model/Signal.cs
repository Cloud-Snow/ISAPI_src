using Newtonsoft.Json.Linq;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model;

internal sealed class Signal : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.JsonConvertible
{
	public string Source { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalActor SignalActor { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalAction SignalAction { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalItem SignalItem { get; set; }

	protected internal override JObject GetJson()
	{
		JObject json = base.GetJson();
		if (SignalActor != null)
		{
			json.Add("Actor", SignalActor.GetJson());
		}
		if (SignalAction != null)
		{
			json.Add("Action", SignalAction.GetJson());
		}
		if (SignalItem != null)
		{
			json.Add("Item", SignalItem.GetJson());
		}
		json.Add("Source", Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.JsonConvertible.CreateStringValueSafely(Source));
		return json;
	}
}
