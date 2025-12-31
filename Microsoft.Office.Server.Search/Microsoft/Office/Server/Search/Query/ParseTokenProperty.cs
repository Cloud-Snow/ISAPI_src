namespace Microsoft.Office.Server.Search.Query;

internal class ParseTokenProperty : Microsoft.Office.Server.Search.Query.ParseToken
{
	private bool m_excluded;

	private string m_strProp;

	private ushort m_dbType;

	private uint m_flags;

	private Microsoft.Office.Server.Search.Query.ParseOperation m_op;

	private Microsoft.Office.Server.Search.Query.ParseValue m_value;

	private PropertyInformation m_propertyInfo;

	internal bool Excluded => m_excluded;

	internal string Property => m_strProp;

	internal ushort DBTYPE => m_dbType;

	internal uint Flags => m_flags;

	internal Microsoft.Office.Server.Search.Query.ParseOperation Op => m_op;

	internal Microsoft.Office.Server.Search.Query.ParseValue Value => m_value;

	internal PropertyInformation PropertyInformation => m_propertyInfo;

	internal ParseTokenProperty(string rawString, bool excluded, string strProp, ushort dbType, uint flags, Microsoft.Office.Server.Search.Query.ParseOperation op, Microsoft.Office.Server.Search.Query.ParseValue value)
		: base(rawString, Microsoft.Office.Server.Search.Query.ParseTokenType.Property, Microsoft.Office.Server.Search.Query.ParseTokenCategory.ForProperties)
	{
		m_excluded = excluded;
		m_strProp = strProp;
		m_dbType = dbType;
		m_flags = flags;
		m_op = op;
		m_value = value;
	}

	internal ParseTokenProperty(string rawString, bool excluded, string strProp, PropertyInformation propertyInfo, Microsoft.Office.Server.Search.Query.ParseOperation op, Microsoft.Office.Server.Search.Query.ParseValue value)
		: base(rawString, Microsoft.Office.Server.Search.Query.ParseTokenType.Property, Microsoft.Office.Server.Search.Query.ParseTokenCategory.ForProperties)
	{
		m_excluded = excluded;
		m_strProp = strProp;
		m_propertyInfo = propertyInfo;
		m_op = op;
		m_value = value;
	}
}
