using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
public enum SynonymExpansionType
{
	[EnumMember]
	OneWay,
	[EnumMember]
	TwoWay
}
