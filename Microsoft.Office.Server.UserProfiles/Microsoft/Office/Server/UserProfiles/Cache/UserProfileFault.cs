using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract(Name = "UserProfileFault", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal class UserProfileFault
{
	[DataMember]
	internal Microsoft.Office.Server.UserProfiles.Cache.UserProfileFaultCodes FaultCode { get; set; }

	[DataMember]
	internal string FailureDetail { get; set; }

	internal UserProfileFault()
	{
		FaultCode = Microsoft.Office.Server.UserProfiles.Cache.UserProfileFaultCodes.UnknownError;
		FailureDetail = string.Empty;
	}

	internal UserProfileFault(string failureDetail)
	{
		FaultCode = Microsoft.Office.Server.UserProfiles.Cache.UserProfileFaultCodes.UnknownError;
		FailureDetail = failureDetail;
	}
}
