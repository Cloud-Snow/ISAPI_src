using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class RefactoringTask
{
	private Microsoft.Office.Server.Search.Administration.RefactoringTaskCollection collection;

	private SearchServiceApplication searchApp;

	private int id;

	private int actionId;

	private DateTime taskAssignedTime;

	private Guid sourceComponentId;

	private Guid destinationComponentId;

	private Microsoft.Office.Server.Search.Administration.RefactoringTaskType taskType;

	private long currentDocId;

	private long endDocId;

	private int successfullyCopied;

	private int totalToCopy;

	private Microsoft.Office.Server.Search.Administration.RefactoringTaskState taskState;

	private List<int> parts;

	public SearchServiceApplication SearchApplication => searchApp;

	public int Id => id;

	public DateTime TaskAssignedTime => taskAssignedTime;

	public Guid SourceComponentId => sourceComponentId;

	public Guid DestinationComponentId => destinationComponentId;

	public long CurrentDocId => currentDocId;

	public long EndDocId => endDocId;

	public int SuccessfullyCopied => successfullyCopied;

	public int TotalToCopy => totalToCopy;

	public Microsoft.Office.Server.Search.Administration.RefactoringTaskType TaskType => taskType;

	public Microsoft.Office.Server.Search.Administration.RefactoringTaskState State => taskState;

	public int Progress
	{
		get
		{
			if (TotalToCopy <= 0)
			{
				return 0;
			}
			return (int)(100L * (long)SuccessfullyCopied / TotalToCopy);
		}
	}

	public List<int> Parts
	{
		get
		{
			if (parts == null)
			{
				ReadTaskDetails();
			}
			return parts;
		}
	}

	internal RefactoringTask(Microsoft.Office.Server.Search.Administration.RefactoringTaskCollection collection, Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskInfo source)
	{
		this.collection = collection;
		searchApp = collection.SearchApplication;
		Refresh(source);
	}

	internal RefactoringTask(SearchServiceApplication searchApp, int taskId)
	{
		this.searchApp = searchApp;
		id = taskId;
		Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskInfo source = ReadTaskDetails();
		Refresh(source);
	}

	internal void ReportProgress(long currentDocId, long endDocId, int successfullyCopied, int totalToCopy, Microsoft.Office.Server.Search.Administration.RefactoringTaskState taskState)
	{
		if (currentDocId != this.currentDocId || endDocId != this.endDocId || successfullyCopied != this.successfullyCopied || totalToCopy != this.totalToCopy || taskState != this.taskState)
		{
			searchApp.SettingsSearchApi.ReportRefactoringTask(id, currentDocId, endDocId, successfullyCopied, totalToCopy, (Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskState)taskState);
			this.currentDocId = currentDocId;
			this.endDocId = endDocId;
			this.successfullyCopied = successfullyCopied;
			this.totalToCopy = totalToCopy;
			this.taskState = taskState;
		}
	}

	internal void ReportProgress(long inCurrentDocId, Microsoft.Office.Server.Search.Administration.RefactoringTaskState inTaskState)
	{
		searchApp.SettingsSearchApi.ReportRefactoringTask(id, inCurrentDocId, (Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskState)inTaskState);
		currentDocId = inCurrentDocId;
		taskState = inTaskState;
	}

	internal void Start()
	{
		if (taskState == Microsoft.Office.Server.Search.Administration.RefactoringTaskState.NotStarted)
		{
			searchApp.SettingsSearchApi.ReportRefactoringTask(id, currentDocId, endDocId, successfullyCopied, totalToCopy, Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskState.InProgress);
			taskState = Microsoft.Office.Server.Search.Administration.RefactoringTaskState.InProgress;
		}
	}

	public void Delete()
	{
		searchApp.SettingsSearchApi.DeleteRefactoringTask(Id);
		if (collection != null)
		{
			collection.ForceRefresh();
		}
	}

	internal List<Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchInfo> GetBatches(long startDocId)
	{
		return searchApp.SettingsSearchApi.GetRefactoringTaskBatches(id, startDocId);
	}

	internal void GetBatchesInfo(out long currentDocID, out long lastScheduled)
	{
		searchApp.SettingsSearchApi.GetRefactoringTaskInfo(id, out currentDocID, out lastScheduled);
	}

	internal void CreateBatch(long startDocId, long endDocId, string serverName)
	{
		searchApp.SettingsSearchApi.CreateRefactoringTaskBatch(id, startDocId, endDocId, -1, serverName);
	}

	internal void CreateBatch(long startDocId, long endDocId, int numOfDocs, string serverName)
	{
		searchApp.SettingsSearchApi.CreateRefactoringTaskBatch(id, startDocId, endDocId, numOfDocs, serverName);
	}

	internal void Refresh(Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskInfo source)
	{
		id = source.id;
		actionId = source.actionId;
		taskAssignedTime = source.taskAssignedTime;
		sourceComponentId = source.sourceComponentId;
		destinationComponentId = source.destinationComponentId;
		taskType = (Microsoft.Office.Server.Search.Administration.RefactoringTaskType)Enum.Parse(typeof(Microsoft.Office.Server.Search.Administration.RefactoringTaskType), source.taskType);
		currentDocId = source.currentDocId;
		endDocId = source.endDocId;
		successfullyCopied = source.successfullyCopied;
		totalToCopy = source.totalToCopy;
		taskState = (Microsoft.Office.Server.Search.Administration.RefactoringTaskState)source.taskState;
	}

	private Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskInfo ReadTaskDetails()
	{
		List<int> list;
		Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskInfo refactoringTask = searchApp.SettingsSearchApi.GetRefactoringTask(id, out list);
		parts = list;
		return refactoringTask;
	}
}
