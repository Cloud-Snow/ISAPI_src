namespace Microsoft.Office.Server.Search.Query;

internal class ParseTokenFreetext : Microsoft.Office.Server.Search.Query.ParseToken
{
	internal ParseTokenFreetext(string rawString)
		: base(rawString, Microsoft.Office.Server.Search.Query.ParseTokenType.Freetext, Microsoft.Office.Server.Search.Query.ParseTokenCategory.ForFreetext)
	{
	}
}
