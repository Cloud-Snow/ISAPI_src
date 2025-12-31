using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
public enum FeaturedContentSortField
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
	Uri,
	[EnumMember]
	Position
}
