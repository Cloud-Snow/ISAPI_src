using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles;

[DataContract(Name = "FeedCacheFaultCodes", Namespace = "http://Microsoft/Office/Server/FeedCache")]
internal enum FeedCacheFaultCodes
{
	[EnumMember]
	UnknownError,
	[EnumMember]
	InvalidInput,
	[EnumMember]
	InvalidConfiguration
}
