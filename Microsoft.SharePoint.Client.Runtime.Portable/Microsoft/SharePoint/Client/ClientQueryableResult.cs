using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client;

internal class ClientQueryableResult<T> : IFromJson, IEnumerable<T>, IEnumerable where T : ClientObject
{
	private List<T> m_data;

	void IFromJson.FromJson(JsonReader reader)
	{
		if (reader == null)
		{
			throw new ArgumentNullException("reader");
		}
		m_data = new List<T>();
		if (reader.PeekTokenType() == JsonTokenType.Null)
		{
			reader.ReadObject();
			return;
		}
		if (reader.PeekTokenType() == JsonTokenType.ArrayStart)
		{
			object[] array = reader.ReadObjectArray(typeof(T));
			for (int i = 0; i < array.Length; i++)
			{
				m_data.Add(array[i] as T);
			}
			return;
		}
		reader.ReadObjectStart();
		bool flag = false;
		while (reader.PeekTokenType() != JsonTokenType.ObjectEnd)
		{
			string text = reader.PeekName();
			if (text == "_Child_Items_")
			{
				reader.ReadName();
				object[] array2 = reader.ReadObjectArray(typeof(T));
				if (!flag)
				{
					for (int j = 0; j < array2.Length; j++)
					{
						m_data.Add(array2[j] as T);
					}
					flag = true;
				}
			}
			else
			{
				reader.ReadName();
				reader.ReadObject();
			}
		}
		reader.ReadObjectEnd();
	}

	bool IFromJson.CustomFromJson(JsonReader reader)
	{
		return false;
	}

	public IEnumerator<T> GetEnumerator()
	{
		if (m_data == null)
		{
			throw new ClientRequestException(Resources.GetString("QueryableResultNotAvailable"));
		}
		return m_data.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}
}
