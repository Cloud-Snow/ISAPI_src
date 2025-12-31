using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration;

internal abstract class RefactoringTaskScheduler
{
	private Microsoft.Office.Server.Search.Administration.RefactoringTask task;

	protected List<Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchInfo> batches;

	public List<Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchInfo> Batches => batches;

	public Microsoft.Office.Server.Search.Administration.RefactoringTask Task => task;

	public virtual Guid TargetDatabaseId
	{
		get
		{
			if (Task.DestinationComponentId != Guid.Empty)
			{
				return Task.DestinationComponentId;
			}
			return Task.SourceComponentId;
		}
	}

	public RefactoringTaskScheduler(Microsoft.Office.Server.Search.Administration.RefactoringTask task)
	{
		this.task = task;
	}

	public abstract void Refresh();

	public abstract bool ScheduleNextBatchOn(string server);

	public abstract string GetErrorMessageFromBatch(Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchInfo batch);

	public static Microsoft.Office.Server.Search.Administration.RefactoringTaskScheduler CreateScheduler(Microsoft.Office.Server.Search.Administration.RefactoringTask task)
	{
		if (task.TaskType == Microsoft.Office.Server.Search.Administration.RefactoringTaskType.LinksStoreMove || task.TaskType == Microsoft.Office.Server.Search.Administration.RefactoringTaskType.LinksStoreSearchAnalyticsMove)
		{
			return new Microsoft.Office.Server.Search.Administration.LinksStoreTaskScheduler(task);
		}
		throw new ArgumentOutOfRangeException("task");
	}
}
