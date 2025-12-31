using System.Runtime.Serialization;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents a direction parameter for methods on LobSystem objects.</summary>
[DataContract]
public enum DirectionType
{
	/// <summary>Specifies an input-only parameter.</summary>
	[EnumMember]
	In = 1,
	/// <summary>Specifies an output-only parameter.</summary>
	[EnumMember]
	Out,
	/// <summary>Specifies an input and output parameter.</summary>
	[EnumMember]
	InOut,
	/// <summary>Specifies a parameter representing the return value from the final .NET Framework method invocation on the LobSystem object.</summary>
	[EnumMember]
	Return
}
