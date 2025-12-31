using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract(Name = "FaultCodes", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal enum UserProfileFaultCodes
{
	[EnumMember]
	UnknownError,
	[EnumMember]
	InvalidInput,
	[EnumMember]
	InvalidConfiguration
}
