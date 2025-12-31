using System;

namespace Microsoft.SharePoint.Client.Microfeed;

[Flags]
public enum MicrofeedDataLinkType
{
	None = 0,
	Uri = 1,
	String = 2,
	DocumentLibrary = 4,
	FollowedContentUri = 8,
	DateTime = 0x20,
	NumericString = 0x40,
	Document = 0x80,
	Tag = 0x100,
	Interest = 0x200,
	User = 0x400
}
