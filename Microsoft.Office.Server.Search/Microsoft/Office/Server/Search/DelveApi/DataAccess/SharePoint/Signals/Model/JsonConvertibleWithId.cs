using System.Collections.Generic;
using Newtonsoft.Json.Linq;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model;

internal abstract class JsonConvertibleWithId : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.JsonConvertibleWithPropertyBag
{
	public string Id { get; set; }

	protected internal override JObject GetJson()
	{
		JObject jObject = new JObject();
		jObject.Add("Id", Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.JsonConvertible.CreateStringValueSafely(Id));
		JObject jObject2 = jObject;
		foreach (KeyValuePair<string, JToken> item in base.GetJson())
		{
			jObject2.Add(item.Key, item.Value);
		}
		return jObject2;
	}
}
