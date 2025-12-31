using System;

namespace Microsoft.Office.Server.Microfeed;

[Flags]
internal enum MicroBlogItemRepository
{
	None = 0,
	PublishedFeed = 1,
	ConsolidatedFeed = 2,
	CategoricalFeed = 4
}
