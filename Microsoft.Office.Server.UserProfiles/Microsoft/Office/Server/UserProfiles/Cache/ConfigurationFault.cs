using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract(Name = "ConfigurationFault", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal sealed class ConfigurationFault : Microsoft.Office.Server.UserProfiles.Cache.UserProfileFault
{
	internal ConfigurationFault()
	{
		base.FaultCode = Microsoft.Office.Server.UserProfiles.Cache.UserProfileFaultCodes.InvalidConfiguration;
	}

	internal ConfigurationFault(string failureDetail)
		: base(failureDetail)
	{
		base.FaultCode = Microsoft.Office.Server.UserProfiles.Cache.UserProfileFaultCodes.InvalidConfiguration;
	}
}
