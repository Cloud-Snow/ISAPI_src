using System;

namespace Microsoft.SharePoint;

[Flags]
internal enum SPListPropertyFlags2 : long
{
	ParserDisabled = 1L,
	CrawlNonDefaultViews = 2L,
	HasRestrictedItem = 4L,
	FileSavePostProcessingEnabled = 8L,
	InvalidFlags = -1L
}
