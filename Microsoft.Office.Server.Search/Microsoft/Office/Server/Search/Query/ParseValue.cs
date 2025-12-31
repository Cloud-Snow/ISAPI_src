namespace Microsoft.Office.Server.Search.Query;

internal class ParseValue
{
	private Microsoft.Office.Server.Search.Query.ParseValueType m_type;

	private string m_value;

	internal Microsoft.Office.Server.Search.Query.ParseValueType Type => m_type;

	internal string Value => m_value;

	internal ParseValue(Microsoft.Office.Server.Search.Query.ParseValueType type, string value)
	{
		m_type = type;
		m_value = value;
	}
}
