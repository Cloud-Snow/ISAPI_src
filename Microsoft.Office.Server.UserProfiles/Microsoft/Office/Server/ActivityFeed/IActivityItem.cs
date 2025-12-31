using System;

namespace Microsoft.Office.Server.ActivityFeed;

internal interface IActivityItem
{
	Guid PartitionId { get; set; }

	DateTime CreationTime { get; set; }

	DateTime LastUpdateTime { get; set; }

	void Initialize(ActivityManager objManager, Microsoft.Office.Server.ActivityFeed.IActivityItem parent, bool isNew);

	void Remove();

	void Commit();

	void Refresh(bool discardChanges);
}
