using System.Collections.Generic;
using System.Reflection;

namespace Microsoft.SharePoint.Client;

public class ClientDictionaryResultHandler<T> : IFromJson
{
	private IDictionary<string, T> m_dict;

	public ClientDictionaryResultHandler(IDictionary<string, T> dict)
	{
		m_dict = dict;
	}

	void IFromJson.FromJson(JsonReader reader)
	{
		Dictionary<string, object> dictionary = reader.ReadDictionary();
		if (dictionary == null)
		{
			return;
		}
		foreach (KeyValuePair<string, object> item in dictionary)
		{
			if (item.Value == null && !typeof(T).GetTypeInfo().IsValueType)
			{
				m_dict[item.Key] = default(T);
			}
			else if (item.Value is T)
			{
				m_dict[item.Key] = (T)item.Value;
			}
		}
	}

	bool IFromJson.CustomFromJson(JsonReader reader)
	{
		return false;
	}
}
