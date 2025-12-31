using System;

namespace Microsoft.Office.Server.ActivityFeed;

[Flags]
internal enum WriteParameterType
{
	Never = 0,
	InsertOnly = 1,
	UpdateOnly = 2,
	DeleteOnly = 4,
	InsertAndUpdate = 3,
	InsertAndDelete = 5,
	UpdateAndDelete = 6,
	Always = 7
}
