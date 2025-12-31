using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
public enum SynonymSortField
{
	[EnumMember]
	Name = 0,
	[EnumMember]
	LastChanged = 1,
	[EnumMember]
	StartDate = 2,
	[EnumMember]
	EndDate = 3,
	[EnumMember]
	Term = 7
}
