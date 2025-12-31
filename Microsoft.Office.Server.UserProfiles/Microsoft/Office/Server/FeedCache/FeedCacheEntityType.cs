using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.FeedCache;

[DataContract(Name = "ET", Namespace = "http://Microsoft/Office/Server/FeedCache")]
[Flags]
internal enum FeedCacheEntityType
{
	[EnumMember]
	Unknown = 0,
	[EnumMember]
	User = 1,
	[EnumMember]
	Document = 2,
	[EnumMember]
	Site = 8,
	[EnumMember]
	Tag = 0x10,
	[EnumMember]
	Group = 0x20,
	NoHomeGeo = 0x10,
	UseUniqueRegion = 0x21,
	UseUniqueID = 0x12,
	DefaultFollowedTypes = 0x13
}
