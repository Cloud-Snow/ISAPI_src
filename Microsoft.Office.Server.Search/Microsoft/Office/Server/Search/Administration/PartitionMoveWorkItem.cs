using System;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class PartitionMoveWorkItem
{
	public readonly Microsoft.Office.Server.Search.Administration.WorkItemType Type;

	public readonly int PartitionID;

	public readonly Guid SourceID;

	public readonly Guid DestinationID;

	public readonly int DocumentCount;

	private Microsoft.Office.Server.Search.Administration.WorkItemState state;

	private int percentProgress;

	private TimeSpan timeToCompletion;

	private DateTime lastUpdatedTime;

	private int attemptNumber;

	private string statusMessage;

	private object stateLock;

	public PartitionMoveWorkItem(Microsoft.Office.Server.Search.Administration.WorkItemType type, Microsoft.Office.Server.Search.Administration.PartitionMove partitionMove)
	{
		Type = type;
		PartitionID = partitionMove.PartitionID;
		SourceID = partitionMove.SourceDatabaseID;
		DestinationID = partitionMove.DestinationDatabaseID;
		state = Microsoft.Office.Server.Search.Administration.WorkItemState.Executing;
		DocumentCount = partitionMove.DocumentCount;
		percentProgress = 0;
		timeToCompletion = partitionMove.CurrentWorkItemStatus.TimeToCompletion;
		lastUpdatedTime = DateTime.UtcNow;
		attemptNumber = 0;
		statusMessage = string.Empty;
		stateLock = new object();
	}

	public bool UpdateStatus(Microsoft.Office.Server.Search.Administration.WorkItemStatus statusUpdate)
	{
		if (state != Microsoft.Office.Server.Search.Administration.WorkItemState.Cancelling)
		{
			lock (stateLock)
			{
				if (state == Microsoft.Office.Server.Search.Administration.WorkItemState.Cancelling)
				{
					state = Microsoft.Office.Server.Search.Administration.WorkItemState.Failed;
					return false;
				}
				state = statusUpdate.State;
				percentProgress = statusUpdate.PercentProgress;
				timeToCompletion = statusUpdate.TimeToCompletion;
				lastUpdatedTime = DateTime.UtcNow;
				attemptNumber = statusUpdate.AttemptNumber;
				statusMessage = statusUpdate.Message;
				return true;
			}
		}
		state = Microsoft.Office.Server.Search.Administration.WorkItemState.Failed;
		return false;
	}

	public Microsoft.Office.Server.Search.Administration.WorkItemStatus GetStatus()
	{
		lock (stateLock)
		{
			Microsoft.Office.Server.Search.Administration.WorkItemStatus workItemStatus = new Microsoft.Office.Server.Search.Administration.WorkItemStatus(state, percentProgress, timeToCompletion, lastUpdatedTime);
			workItemStatus.AttemptNumber = attemptNumber;
			workItemStatus.Message = statusMessage;
			return workItemStatus;
		}
	}

	public void CancelIfExceedsHeartbeat(TimeSpan heartbeatInterval)
	{
		if (state != Microsoft.Office.Server.Search.Administration.WorkItemState.Executing)
		{
			return;
		}
		lock (stateLock)
		{
			if (state == Microsoft.Office.Server.Search.Administration.WorkItemState.Executing && DateTime.UtcNow - lastUpdatedTime > heartbeatInterval)
			{
				state = Microsoft.Office.Server.Search.Administration.WorkItemState.Cancelling;
			}
		}
	}
}
