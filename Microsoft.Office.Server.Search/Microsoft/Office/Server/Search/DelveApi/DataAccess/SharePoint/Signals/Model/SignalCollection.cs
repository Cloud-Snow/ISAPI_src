using System.Collections;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model;

internal sealed class SignalCollection : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.JsonConvertible, IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal>, IEnumerable
{
	private readonly IList<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal> signals = new List<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal>();

	public int Count => signals.Count;

	public IEnumerator<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal> GetEnumerator()
	{
		return signals.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public void Add(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal)
	{
		signals.Add(signal);
	}

	public void Add(IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal> signals)
	{
		foreach (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal in signals)
		{
			Add(signal);
		}
	}

	protected internal override JObject GetJson()
	{
		JArray jArray = new JArray();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal in signals)
		{
			jArray.Add(signal.GetJson());
		}
		JObject json = base.GetJson();
		json.Add("signals", jArray);
		return json;
	}

	public JArray GetInnerJson()
	{
		JArray jArray = new JArray();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal in signals)
		{
			jArray.Add(signal.GetJson());
		}
		return jArray;
	}
}
