using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles;

[DataContract(Name = "FeedCacheFault", Namespace = "http://Microsoft/Office/Server/FeedCache")]
internal class FeedCacheFault
{
	[DataMember]
	internal Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes FaultCode { get; set; }

	[DataMember]
	internal string FailureDetail { get; set; }

	internal FeedCacheFault(string message, Microsoft.Office.Server.UserProfiles.FeedCacheFaultCodes faultCode)
	{
		FailureDetail = message;
		FaultCode = faultCode;
	}
}
