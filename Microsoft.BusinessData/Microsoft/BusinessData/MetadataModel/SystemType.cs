using System.Runtime.Serialization;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents an enumerator that identifies the type of the LobSystem object.</summary>
[DataContract]
public enum SystemType
{
	/// <summary>Specifies that the back-end system is a database. (=1)</summary>
	[EnumMember]
	Database = 1,
	/// <summary>Specifies that the back-end system is a Web service. (=2)</summary>
	[EnumMember]
	WebService = 2,
	/// <summary>Specifies custom back-end system connection logic. (=6)</summary>
	[EnumMember]
	Custom = 6,
	/// <summary>Specifies the back-end system is a Windows Communication Foundation Web service. (=8)</summary>
	[EnumMember]
	Wcf = 8,
	/// <summary>Specifies that the back-end system is a .NET Framework assembly. (=9)</summary>
	[EnumMember]
	DotNetAssembly = 9,
	[EnumMember]
	OData = 10
}
