namespace Microsoft.SharePoint.Client;

/// <typeparam name="T"></typeparam>
public class ClientArrayResult<T> : IFromJson
{
	private T[] m_value;

	public T[] Value => m_value;

	void IFromJson.FromJson(JsonReader reader)
	{
		m_value = reader.ReadArray<T>();
	}

	bool IFromJson.CustomFromJson(JsonReader reader)
	{
		return false;
	}

	public ClientArrayResult()
	{
	}
}
