using System;
using System.Collections.Generic;
using System.Globalization;
using Newtonsoft.Json.Linq;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model;

internal sealed class SignalAction : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.JsonConvertibleWithPropertyBag
{
	private const string Iso8601DateTimePatternId = "o";

	public string ActionType { get; set; }

	public DateTime UserTime { get; set; }

	public DateTime Expires { get; set; }

	public SignalAction(string actionType)
	{
		ActionType = actionType;
	}

	protected internal override JObject GetJson()
	{
		JObject jObject = new JObject();
		jObject.Add("ActionType", Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.JsonConvertible.CreateStringValueSafely(ActionType));
		JObject jObject2 = jObject;
		if (UserTime != DateTime.MinValue)
		{
			jObject2.Add("UserTime", JValue.CreateString(UserTime.ToString("o", CultureInfo.InvariantCulture)));
		}
		if (Expires != DateTime.MinValue)
		{
			jObject2.Add("Expires", JValue.CreateString(Expires.ToString("o", CultureInfo.InvariantCulture)));
		}
		foreach (KeyValuePair<string, JToken> item in base.GetJson())
		{
			jObject2.Add(item.Key, item.Value);
		}
		return jObject2;
	}
}
