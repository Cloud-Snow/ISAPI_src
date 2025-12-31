using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal enum LinguisticTermType
{
	[EnumMember]
	INCLUSION,
	[EnumMember]
	EXCLUSION
}
