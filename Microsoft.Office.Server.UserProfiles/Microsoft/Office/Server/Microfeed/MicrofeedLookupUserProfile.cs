using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Microfeed;

[DataContract(Name = "UPL", Namespace = "http://Microsoft/Office/Server/FeedCache")]
public enum MicrofeedLookupUserProfile
{
	[EnumMember]
	ByEmail,
	[EnumMember]
	ByAccountName,
	[EnumMember]
	BySid
}
