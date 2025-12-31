using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
public enum KeywordSortField
{
	[EnumMember]
	Term,
	[EnumMember]
	LastChanged
}
