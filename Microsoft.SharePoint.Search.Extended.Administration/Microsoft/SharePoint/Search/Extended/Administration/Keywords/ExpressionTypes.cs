using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
public enum ExpressionTypes : byte
{
	[EnumMember]
	AND,
	[EnumMember]
	NOT,
	[EnumMember]
	OR,
	[EnumMember]
	MATCH
}
