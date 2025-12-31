using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Microfeed;

[DataContract(Name = "CDT", Namespace = "http://Microsoft/Office/Server/Microfeed")]
[Flags]
internal enum SPMicrofeedContentDataTypes
{
	None = 0,
	[EnumMember]
	Uri = 1,
	[EnumMember]
	String = 2,
	[EnumMember]
	AccountName = 4,
	[EnumMember]
	ContentUri = 8,
	[EnumMember]
	DataLink = 0x10,
	[EnumMember]
	Tag = 0x20
}
