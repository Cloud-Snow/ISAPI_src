using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
public enum BestBetSortField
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
