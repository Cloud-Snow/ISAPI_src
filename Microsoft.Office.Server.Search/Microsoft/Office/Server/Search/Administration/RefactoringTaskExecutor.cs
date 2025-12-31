using System;

namespace Microsoft.Office.Server.Search.Administration;

internal abstract class RefactoringTaskExecutor
{
	private SearchServiceApplication searchApp;

	private Microsoft.Office.Server.Search.Administration.RefactoringTask task;

	public SearchServiceApplication SearchApplication
	{
		get
		{
			return searchApp;
		}
		set
		{
			searchApp = value;
		}
	}

	public Microsoft.Office.Server.Search.Administration.RefactoringTask Task => task;

	internal RefactoringTaskExecutor(SearchServiceApplication searchApp, Microsoft.Office.Server.Search.Administration.RefactoringTask task)
	{
		this.searchApp = searchApp;
		this.task = task;
	}

	public abstract void ExecuteBatch(Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchInfo batch);

	public static Microsoft.Office.Server.Search.Administration.RefactoringTaskExecutor CreateExecutor(SearchServiceApplication searchApp, Microsoft.Office.Server.Search.Administration.RefactoringTask task)
	{
		if (task.TaskType == Microsoft.Office.Server.Search.Administration.RefactoringTaskType.LinksStoreMove)
		{
			return new Microsoft.Office.Server.Search.Administration.LinksStoreQLogMoveTaskExecutor(searchApp, task);
		}
		if (task.TaskType == Microsoft.Office.Server.Search.Administration.RefactoringTaskType.LinksStoreSearchAnalyticsMove)
		{
			return new Microsoft.Office.Server.Search.Administration.LinksStoreSearchAnalyticsMoveTaskExecutor(searchApp, task);
		}
		throw new ArgumentOutOfRangeException("task");
	}
}
