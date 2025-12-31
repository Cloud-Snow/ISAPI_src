using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Linguistics;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
public enum LinguisticType
{
	[EnumMember]
	SPELLCHECKING,
	[EnumMember]
	ENTITYEXTRACTION,
	[EnumMember]
	UNKNOWN
}
