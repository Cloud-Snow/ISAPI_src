using Newtonsoft.Json.Linq;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model;

internal abstract class JsonConvertible
{
	protected internal virtual JObject GetJson()
	{
		return new JObject();
	}

	public sealed override string ToString()
	{
		return GetJson().ToString();
	}

	protected static JValue CreateStringValueSafely(string value)
	{
		if (value == null)
		{
			return JValue.CreateNull();
		}
		return JValue.CreateString(value);
	}
}
