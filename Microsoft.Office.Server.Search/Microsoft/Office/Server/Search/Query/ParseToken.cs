namespace Microsoft.Office.Server.Search.Query;

internal class ParseToken
{
	private Microsoft.Office.Server.Search.Query.ParseTokenType m_tokenType;

	private Microsoft.Office.Server.Search.Query.ParseTokenCategory m_tokenCategory;

	private string m_rawString;

	internal string RawString => m_rawString;

	internal Microsoft.Office.Server.Search.Query.ParseTokenType TokenType => m_tokenType;

	internal Microsoft.Office.Server.Search.Query.ParseTokenCategory TokenCategory
	{
		get
		{
			return m_tokenCategory;
		}
		set
		{
			m_tokenCategory = value;
		}
	}

	internal ParseToken(string rawString, Microsoft.Office.Server.Search.Query.ParseTokenType tokenType)
		: this(rawString, tokenType, Microsoft.Office.Server.Search.Query.ParseTokenCategory.Undefined)
	{
	}

	protected ParseToken(string rawString, Microsoft.Office.Server.Search.Query.ParseTokenType tokenType, Microsoft.Office.Server.Search.Query.ParseTokenCategory tokenCategory)
	{
		m_tokenType = tokenType;
		m_tokenCategory = tokenCategory;
		m_rawString = rawString;
	}
}
