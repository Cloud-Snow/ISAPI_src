using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
public enum SortDirection
{
	[EnumMember]
	Ascending,
	[EnumMember]
	Descending
}
