namespace Microsoft.SharePoint.Client;

public class ClientResult<T> : IFromJson
{
	private T m_value;

	public T Value => m_value;

	void IFromJson.FromJson(JsonReader reader)
	{
		m_value = reader.Read<T>();
	}

	bool IFromJson.CustomFromJson(JsonReader reader)
	{
		return false;
	}
}
