using System;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class PartitionMove
{
	public readonly Guid SSAID;

	public readonly Guid SourceDatabaseID;

	public readonly Guid DestinationDatabaseID;

	public readonly int PartitionID;

	public readonly int DocumentCount;

	public Microsoft.Office.Server.Search.Administration.PartitionLocation Location;

	public Microsoft.Office.Server.Search.Administration.WorkItemType CurrentWorkItemType;

	public Microsoft.Office.Server.Search.Administration.WorkItemStatus CurrentWorkItemStatus;

	public PartitionMove(Guid SSAID, int partitionID, int documentCount, Guid sourceDatabaseID, Guid destinationDatabaseID)
	{
		this.SSAID = SSAID;
		PartitionID = partitionID;
		DocumentCount = documentCount;
		SourceDatabaseID = sourceDatabaseID;
		DestinationDatabaseID = destinationDatabaseID;
		Location = Microsoft.Office.Server.Search.Administration.PartitionLocation.Source;
		CurrentWorkItemType = Microsoft.Office.Server.Search.Administration.WorkItemType.None;
		CurrentWorkItemStatus = new Microsoft.Office.Server.Search.Administration.WorkItemStatus(Microsoft.Office.Server.Search.Administration.WorkItemState.Complete, 0, new TimeSpan(0L), DateTime.UtcNow);
		CurrentWorkItemStatus.AttemptNumber = 0;
		CurrentWorkItemStatus.Message = string.Empty;
	}

	public override bool Equals(object obj)
	{
		if (obj is Microsoft.Office.Server.Search.Administration.PartitionMove)
		{
			Microsoft.Office.Server.Search.Administration.PartitionMove partitionMove = obj as Microsoft.Office.Server.Search.Administration.PartitionMove;
			if (partitionMove.SSAID == SSAID && partitionMove.PartitionID == PartitionID && partitionMove.SourceDatabaseID == SourceDatabaseID && partitionMove.DestinationDatabaseID == DestinationDatabaseID)
			{
				return true;
			}
			return false;
		}
		return base.Equals(obj);
	}

	public override int GetHashCode()
	{
		string text = SSAID.ToString() + PartitionID + SourceDatabaseID.ToString() + DestinationDatabaseID.ToString();
		return text.GetHashCode();
	}

	public static int DocumentCountDescComparer(Microsoft.Office.Server.Search.Administration.PartitionMove x, Microsoft.Office.Server.Search.Administration.PartitionMove y)
	{
		return y.DocumentCount - x.DocumentCount;
	}
}
