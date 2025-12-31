using System.Collections.Generic;
using Newtonsoft.Json.Linq;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model;

internal abstract class JsonConvertibleWithPropertyBag : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.JsonConvertible
{
	private IDictionary<string, string> propertyBag;

	private static readonly JObject MetaData = new JObject { 
	{
		"type",
		JValue.CreateString("SP.KeyValue")
	} };

	private static readonly JValue StringDesignator = JValue.CreateString("Edm.String");

	public IDictionary<string, string> PropertyBag
	{
		get
		{
			if (propertyBag == null)
			{
				propertyBag = new Dictionary<string, string>();
			}
			return propertyBag;
		}
	}

	protected internal override JObject GetJson()
	{
		JObject json = base.GetJson();
		if (propertyBag != null && 0 < propertyBag.Count)
		{
			JArray jArray = new JArray();
			foreach (KeyValuePair<string, string> item2 in propertyBag)
			{
				string value = item2.Value ?? string.Empty;
				JValue value2 = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.JsonConvertible.CreateStringValueSafely(value);
				JObject jObject = new JObject();
				jObject.Add("__metadata", MetaData);
				jObject.Add("Key", Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.JsonConvertible.CreateStringValueSafely(item2.Key));
				jObject.Add("Value", value2);
				jObject.Add("ValueType", StringDesignator);
				JObject item = jObject;
				jArray.Add(item);
			}
			json.Add("Properties", new JObject { { "results", jArray } });
		}
		return json;
	}
}
