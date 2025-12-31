using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract(Name = "UnknownFault", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal sealed class UnknownFault : Microsoft.Office.Server.UserProfiles.Cache.UserProfileFault
{
	internal UnknownFault()
	{
	}

	internal UnknownFault(string failureDetail)
		: base(failureDetail)
	{
	}
}
