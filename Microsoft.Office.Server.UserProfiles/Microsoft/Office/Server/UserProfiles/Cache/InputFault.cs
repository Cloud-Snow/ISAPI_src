using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract(Name = "InputFault", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal sealed class InputFault : Microsoft.Office.Server.UserProfiles.Cache.UserProfileFault
{
	internal InputFault()
	{
		base.FaultCode = Microsoft.Office.Server.UserProfiles.Cache.UserProfileFaultCodes.InvalidInput;
	}

	internal InputFault(string failureDetail)
		: base(failureDetail)
	{
		base.FaultCode = Microsoft.Office.Server.UserProfiles.Cache.UserProfileFaultCodes.InvalidInput;
	}
}
