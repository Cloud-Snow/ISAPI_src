using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class RefactoringTaskCollection : UpdatableCollection<int, Microsoft.Office.Server.Search.Administration.RefactoringTask>
{
	private int actionId;

	private SearchServiceApplication application;

	internal SearchServiceApplication SearchApplication => application;

	internal RefactoringTaskCollection(SearchServiceApplication application, int actionId)
	{
		this.application = application;
		this.actionId = actionId;
	}

	public Microsoft.Office.Server.Search.Administration.RefactoringTask Create(Microsoft.Office.Server.Search.Administration.RefactoringTaskType taskType, Guid sourceComponentId, Guid destinationComponentId, List<int> parts)
	{
		return Create(taskType, sourceComponentId, destinationComponentId, -1L, -1L, parts);
	}

	public Microsoft.Office.Server.Search.Administration.RefactoringTask Create(Microsoft.Office.Server.Search.Administration.RefactoringTaskType taskType, Guid sourceComponentId, Guid destinationComponentId, long startDocId, long endDocId, List<int> parts)
	{
		Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskInfo source = application.SettingsSearchApi.CreateRefactoringTask(actionId, taskType.ToString(), sourceComponentId, destinationComponentId, startDocId, endDocId, parts);
		Microsoft.Office.Server.Search.Administration.RefactoringTask refactoringTask = new Microsoft.Office.Server.Search.Administration.RefactoringTask(this, source);
		values.Add(refactoringTask.Id, refactoringTask);
		return refactoringTask;
	}

	public bool HasTask(Microsoft.Office.Server.Search.Administration.RefactoringTaskType type, Guid sourceId, Guid destId)
	{
		foreach (Microsoft.Office.Server.Search.Administration.RefactoringTask item in (IEnumerable<Microsoft.Office.Server.Search.Administration.RefactoringTask>)this)
		{
			if (item.TaskType == type && item.SourceComponentId.Equals(sourceId) && item.DestinationComponentId.Equals(destId))
			{
				return true;
			}
		}
		return false;
	}

	protected override void Refresh()
	{
		Dictionary<int, Microsoft.Office.Server.Search.Administration.RefactoringTask> dictionary = new Dictionary<int, Microsoft.Office.Server.Search.Administration.RefactoringTask>();
		foreach (Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskInfo refactoringTask in application.SettingsSearchApi.GetRefactoringTasks(actionId, null))
		{
			if (values != null && values.TryGetValue(refactoringTask.id, out var value))
			{
				value.Refresh(refactoringTask);
			}
			else
			{
				value = new Microsoft.Office.Server.Search.Administration.RefactoringTask(this, refactoringTask);
			}
			dictionary.Add(refactoringTask.id, value);
		}
		values = dictionary;
	}
}
