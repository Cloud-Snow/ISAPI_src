using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class PartitionMoveWorkItemQueue
{
	private static class Strings
	{
		public static readonly string WorkItemCancelling = "Cancelling current work item.";
	}

	public static readonly string HeartbeatIntervalPropertyName = "PartitionMoveHeartbeatInMinutes";

	public static readonly int DefaultHeartbeatIntervalInMinutes = 2880;

	private static Dictionary<Guid, Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItemQueue> Queues = new Dictionary<Guid, Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItemQueue>();

	private SearchServiceApplication ssa;

	private Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor stateAccessor;

	private Dictionary<Microsoft.Office.Server.Search.Administration.PartitionMove, Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItem> workItems;

	private TimeSpan workItemHeartbeatInterval;

	private object queueLock;

	public static Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItemQueue GetQueue(SearchServiceApplication ssa)
	{
		if (!Queues.ContainsKey(ssa.Id))
		{
			int propertyWriteDefaultIfNotFound = Microsoft.Office.Server.Search.Administration.RebalancerUtil.GetPropertyWriteDefaultIfNotFound(ssa, HeartbeatIntervalPropertyName, DefaultHeartbeatIntervalInMinutes);
			Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItemQueue partitionMoveWorkItemQueue = null;
			try
			{
				TimeSpan timeSpan = new TimeSpan(0, propertyWriteDefaultIfNotFound, 0);
				partitionMoveWorkItemQueue = new Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItemQueue(ssa, timeSpan);
				partitionMoveWorkItemQueue.Initialize();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(921693u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "PartitionMoveWorkItemQueue.GetQueue: Failed to initialize queue due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex.Message, ex.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex));
				return null;
			}
			Queues.Add(ssa.Id, partitionMoveWorkItemQueue);
		}
		return Queues[ssa.Id];
	}

	private PartitionMoveWorkItemQueue(SearchServiceApplication ssa, TimeSpan workItemHeartbeatInterval)
	{
		if (ssa == null)
		{
			throw new ArgumentException("SearchServiceApplication is null.");
		}
		this.ssa = ssa;
		stateAccessor = new Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor(this.ssa);
		workItems = new Dictionary<Microsoft.Office.Server.Search.Administration.PartitionMove, Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItem>();
		this.workItemHeartbeatInterval = workItemHeartbeatInterval;
		queueLock = new object();
	}

	public Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItem GetNextWorkItem()
	{
		Microsoft.Office.Server.Search.Administration.PartitionChangeController partitionChangeController = new Microsoft.Office.Server.Search.Administration.PartitionChangeController(ssa);
		Microsoft.Office.Server.Search.Administration.PartitionMoveJobState partitionMoveJobState = Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.WaitingForJob;
		try
		{
			PartitionChangeType changeType = partitionChangeController.GetChangeType();
			if (changeType != PartitionChangeType.Move)
			{
				throw new InvalidOperationException("Expected change type of Move!");
			}
			partitionMoveJobState = (Microsoft.Office.Server.Search.Administration.PartitionMoveJobState)partitionChangeController.GetChangeState(PartitionChangeType.Move);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(921696u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "PartitionMoveWorkItem.GetNextWorkItem: Update failed.  Failed to get change state state due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex.Message, ex.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex));
			return null;
		}
		switch (partitionMoveJobState)
		{
		case Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.WaitingForJob:
			return null;
		default:
			ULS.SendTraceTag(921697u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "PartitionMoveWorkItem.GetNextWorkItem: Invalid job state: {0}", partitionMoveJobState.ToString());
			return null;
		case Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.Executing:
		case Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.Stopping:
		{
			List<Microsoft.Office.Server.Search.Administration.PartitionMove> list = new List<Microsoft.Office.Server.Search.Administration.PartitionMove>();
			try
			{
				list = stateAccessor.GetPartitionMoveStates();
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(921698u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "PartitionMoveWorkItemQueue.GetNextWorkItem: Failed to read partition moves due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex2.Message, ex2.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex2));
				return null;
			}
			lock (queueLock)
			{
				bool flag = false;
				while (!flag)
				{
					flag = UpdateOutstandingWorkItems(partitionMoveJobState, list);
				}
				List<Microsoft.Office.Server.Search.Administration.PartitionMove> list2 = new List<Microsoft.Office.Server.Search.Administration.PartitionMove>();
				foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item in list)
				{
					if (!workItems.ContainsKey(item) && (item.Location != Microsoft.Office.Server.Search.Administration.PartitionLocation.Destination || item.CurrentWorkItemStatus.State != Microsoft.Office.Server.Search.Administration.WorkItemState.Complete || item.CurrentWorkItemType != Microsoft.Office.Server.Search.Administration.WorkItemType.DeleteFromSource) && (partitionMoveJobState != Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.Stopping || item.Location != Microsoft.Office.Server.Search.Administration.PartitionLocation.Source || item.CurrentWorkItemStatus.State != Microsoft.Office.Server.Search.Administration.WorkItemState.Complete || item.CurrentWorkItemType != Microsoft.Office.Server.Search.Administration.WorkItemType.None))
					{
						list2.Add(item);
					}
				}
				List<Guid> list3 = new List<Guid>();
				foreach (Microsoft.Office.Server.Search.Administration.PartitionMove key in workItems.Keys)
				{
					if (key.CurrentWorkItemType == Microsoft.Office.Server.Search.Administration.WorkItemType.DeleteFromSource)
					{
						list3.Add(key.SourceDatabaseID);
					}
					else if (key.CurrentWorkItemType == Microsoft.Office.Server.Search.Administration.WorkItemType.CopyToDestination)
					{
						list3.Add(key.DestinationDatabaseID);
					}
				}
				Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItem partitionMoveWorkItem = null;
				Microsoft.Office.Server.Search.Administration.PartitionMove partitionMove = null;
				foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item2 in list2)
				{
					switch (item2.Location)
					{
					case Microsoft.Office.Server.Search.Administration.PartitionLocation.Source:
						if (!list3.Contains(item2.DestinationDatabaseID))
						{
							partitionMoveWorkItem = new Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItem(Microsoft.Office.Server.Search.Administration.WorkItemType.CopyToDestination, item2);
						}
						break;
					case Microsoft.Office.Server.Search.Administration.PartitionLocation.Both:
						if (!list3.Contains(item2.SourceDatabaseID))
						{
							partitionMoveWorkItem = new Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItem(Microsoft.Office.Server.Search.Administration.WorkItemType.DeleteFromSource, item2);
						}
						break;
					default:
						ULS.SendTraceTag(921728u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Unexpected partition state.  Partition ID {0} Location: {1} Current job state: {2}", item2.PartitionID, item2.Location.ToString(), partitionMoveJobState);
						break;
					}
					if (partitionMoveWorkItem != null)
					{
						partitionMove = item2;
						break;
					}
				}
				if (partitionMoveWorkItem == null)
				{
					return null;
				}
				partitionMove.CurrentWorkItemType = partitionMoveWorkItem.Type;
				partitionMove.CurrentWorkItemStatus.State = Microsoft.Office.Server.Search.Administration.WorkItemState.Executing;
				try
				{
					stateAccessor.SetPartitionMoveState(partitionMove);
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(921731u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "PartitionMoveWorkItem.GetNextWorkItem: Not returning a work item because we failed to persist move state due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex3.Message, ex3.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex3));
					return null;
				}
				workItems.Add(partitionMove, partitionMoveWorkItem);
				return partitionMoveWorkItem;
			}
		}
		}
	}

	private void Initialize()
	{
		Microsoft.Office.Server.Search.Administration.PartitionChangeController partitionChangeController = new Microsoft.Office.Server.Search.Administration.PartitionChangeController(ssa);
		Microsoft.Office.Server.Search.Administration.PartitionMoveJobState partitionMoveJobState = Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.WaitingForJob;
		PartitionChangeType changeType = partitionChangeController.GetChangeType();
		if (changeType != PartitionChangeType.Move)
		{
			throw new InvalidOperationException("Expected change type of Move!");
		}
		if (partitionChangeController.GetChangeState(PartitionChangeType.Move) == 0)
		{
			return;
		}
		List<Microsoft.Office.Server.Search.Administration.PartitionMove> partitionMoveStates = stateAccessor.GetPartitionMoveStates();
		foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item in partitionMoveStates)
		{
			if (item.CurrentWorkItemStatus.State == Microsoft.Office.Server.Search.Administration.WorkItemState.Executing)
			{
				item.CurrentWorkItemStatus.State = Microsoft.Office.Server.Search.Administration.WorkItemState.Failed;
			}
		}
		stateAccessor.SetPartitionMoveStates(partitionMoveStates);
	}

	private bool UpdateOutstandingWorkItems(Microsoft.Office.Server.Search.Administration.PartitionMoveJobState currentJobState, List<Microsoft.Office.Server.Search.Administration.PartitionMove> moves)
	{
		foreach (Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItem value in workItems.Values)
		{
			value.CancelIfExceedsHeartbeat(workItemHeartbeatInterval);
		}
		List<Microsoft.Office.Server.Search.Administration.PartitionMove> list = new List<Microsoft.Office.Server.Search.Administration.PartitionMove>();
		foreach (Microsoft.Office.Server.Search.Administration.PartitionMove move in moves)
		{
			if (!workItems.ContainsKey(move))
			{
				continue;
			}
			Microsoft.Office.Server.Search.Administration.WorkItemStatus currentWorkItemStatus = move.CurrentWorkItemStatus;
			Microsoft.Office.Server.Search.Administration.PartitionLocation location = move.Location;
			Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItem partitionMoveWorkItem = workItems[move];
			Microsoft.Office.Server.Search.Administration.WorkItemStatus status = partitionMoveWorkItem.GetStatus();
			move.CurrentWorkItemStatus.State = status.State;
			move.CurrentWorkItemStatus.PercentProgress = status.PercentProgress;
			move.CurrentWorkItemStatus.TimeToCompletion = status.TimeToCompletion;
			move.CurrentWorkItemStatus.LastUpdateTime = status.LastUpdateTime;
			move.CurrentWorkItemStatus.AttemptNumber = status.AttemptNumber;
			move.CurrentWorkItemStatus.Message = status.Message;
			if (move.CurrentWorkItemStatus.State == Microsoft.Office.Server.Search.Administration.WorkItemState.Complete)
			{
				switch (partitionMoveWorkItem.Type)
				{
				case Microsoft.Office.Server.Search.Administration.WorkItemType.CopyToDestination:
					move.Location = Microsoft.Office.Server.Search.Administration.PartitionLocation.Both;
					break;
				case Microsoft.Office.Server.Search.Administration.WorkItemType.DeleteFromSource:
					move.Location = Microsoft.Office.Server.Search.Administration.PartitionLocation.Destination;
					break;
				}
				list.Add(move);
			}
			else if (move.CurrentWorkItemStatus.State == Microsoft.Office.Server.Search.Administration.WorkItemState.Failed)
			{
				list.Add(move);
			}
			else if (move.CurrentWorkItemStatus.State == Microsoft.Office.Server.Search.Administration.WorkItemState.Cancelling)
			{
				move.CurrentWorkItemStatus.Message = Strings.WorkItemCancelling;
			}
			try
			{
				stateAccessor.SetPartitionMoveState(move);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(921733u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "PartitionMoveWorkItemQueue.UpdateOutstandingWorkItems: Failed to write partition move due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex.Message, ex.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex));
				move.Location = location;
				move.CurrentWorkItemStatus.State = currentWorkItemStatus.State;
				move.CurrentWorkItemStatus.PercentProgress = currentWorkItemStatus.PercentProgress;
				move.CurrentWorkItemStatus.TimeToCompletion = currentWorkItemStatus.TimeToCompletion;
				move.CurrentWorkItemStatus.LastUpdateTime = currentWorkItemStatus.LastUpdateTime;
				move.CurrentWorkItemStatus.AttemptNumber = currentWorkItemStatus.AttemptNumber;
				move.CurrentWorkItemStatus.Message = currentWorkItemStatus.Message;
				return false;
			}
		}
		foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item in list)
		{
			workItems.Remove(item);
		}
		return true;
	}
}
