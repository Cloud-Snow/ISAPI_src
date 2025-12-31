using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
public enum SearchSettingSortField
{
	[EnumMember]
	Name,
	[EnumMember]
	LastChanged,
	[EnumMember]
	StartDate,
	[EnumMember]
	EndDate,
	[EnumMember]
	ManagedResultUri,
	[EnumMember]
	ManagedResultPosition,
	[EnumMember]
	PromotionSpec,
	[EnumMember]
	SynonymTerm
}
