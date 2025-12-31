using System;

namespace Microsoft.SharePoint.Client.Microfeed;

[Flags]
public enum MicroBlogEntityType
{
	None = 0,
	User = 1,
	Document = 2,
	Site = 8,
	Tag = 0x10
}
