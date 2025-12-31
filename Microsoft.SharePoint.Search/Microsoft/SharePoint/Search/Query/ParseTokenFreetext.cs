namespace Microsoft.SharePoint.Search.Query;

internal class ParseTokenFreetext : ParseToken
{
	internal ParseTokenFreetext(string rawString)
		: base(rawString, ParseTokenType.Freetext, ParseTokenCategory.ForFreetext)
	{
	}
}
