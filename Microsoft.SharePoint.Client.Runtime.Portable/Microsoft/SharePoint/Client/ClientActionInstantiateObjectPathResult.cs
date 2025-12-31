using System.Collections.Generic;

namespace Microsoft.SharePoint.Client;

internal class ClientActionInstantiateObjectPathResult : IFromJson
{
	private ObjectPath m_path;

	public ClientActionInstantiateObjectPathResult(ObjectPath path)
	{
		m_path = path;
	}

	void IFromJson.FromJson(JsonReader reader)
	{
		Dictionary<string, object> dictionary = reader.ReadDictionary();
		if (dictionary.ContainsKey("IsNull") && dictionary["IsNull"] is bool)
		{
			m_path.ServerObjectIsNull = (bool)dictionary["IsNull"];
		}
	}

	bool IFromJson.CustomFromJson(JsonReader reader)
	{
		return false;
	}
}
