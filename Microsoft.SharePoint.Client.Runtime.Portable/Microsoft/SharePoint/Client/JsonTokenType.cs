namespace Microsoft.SharePoint.Client;

public enum JsonTokenType
{
	ObjectStart,
	ObjectEnd,
	ArrayStart,
	ArrayEnd,
	String,
	Long,
	ULong,
	Double,
	Boolean,
	DateTime,
	Guid,
	Null,
	Name,
	ByteArray,
	StreamLink
}
