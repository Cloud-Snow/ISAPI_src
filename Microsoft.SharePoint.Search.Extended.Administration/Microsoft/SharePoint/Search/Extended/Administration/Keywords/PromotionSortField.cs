using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
public enum PromotionSortField
{
	[EnumMember]
	Name = 0,
	[EnumMember]
	LastChanged = 1,
	[EnumMember]
	StartDate = 2,
	[EnumMember]
	EndDdate = 3,
	[EnumMember]
	PromotionSpec = 6
}
