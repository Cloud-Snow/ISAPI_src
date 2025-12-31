namespace Microsoft.SharePoint.Search.Query;

internal enum ParseTokenType
{
	EOT,
	LBracket,
	RBracket,
	NOT,
	AND,
	OR,
	Property,
	Freetext
}
