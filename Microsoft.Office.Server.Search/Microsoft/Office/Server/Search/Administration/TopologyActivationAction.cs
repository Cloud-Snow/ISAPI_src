using System;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class TopologyActivationAction
{
	private Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection collection;

	private int id;

	private string name;

	private Guid topologyId;

	private Microsoft.Office.Server.Search.Administration.TopologyActivationActionState state;

	private DateTime? startedTime;

	private DateTime? finishedTime;

	private Microsoft.Office.Server.Search.Administration.RefactoringTaskCollection refactoringTasks;

	public int Id => id;

	public string Name => name;

	public Guid TopologyId => topologyId;

	public Microsoft.Office.Server.Search.Administration.TopologyActivationActionState State
	{
		get
		{
			collection.EnsureRefresh();
			return state;
		}
		set
		{
			Microsoft.Office.Server.Search.Administration.SearchApi settingsSearchApi = collection.SearchApplication.SettingsSearchApi;
			settingsSearchApi.UpdateTopologyActivationAction(Id, (Microsoft.Office.Server.Search.Administration.SearchApi.TopologyActivationActionState)value);
			state = value;
		}
	}

	public bool Finished => State == Microsoft.Office.Server.Search.Administration.TopologyActivationActionState.Finished;

	public Microsoft.Office.Server.Search.Administration.RefactoringTaskCollection RefactoringTasks
	{
		get
		{
			if (refactoringTasks == null)
			{
				refactoringTasks = new Microsoft.Office.Server.Search.Administration.RefactoringTaskCollection(collection.SearchApplication, id);
			}
			return refactoringTasks;
		}
	}

	internal TopologyActivationAction(Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection collection, Microsoft.Office.Server.Search.Administration.SearchApi.TopologyActivationActionInfo source)
	{
		this.collection = collection;
		refactoringTasks = null;
		Refresh(source);
	}

	public void Delete()
	{
		collection.SearchApplication.SettingsSearchApi.DeleteTopologyActivationAction(Id);
		collection.ForceRefresh();
	}

	public void Start()
	{
		if (State == Microsoft.Office.Server.Search.Administration.TopologyActivationActionState.NotStarted)
		{
			State = Microsoft.Office.Server.Search.Administration.TopologyActivationActionState.InProgress;
		}
	}

	public void Finish()
	{
		if (State == Microsoft.Office.Server.Search.Administration.TopologyActivationActionState.InProgress)
		{
			State = Microsoft.Office.Server.Search.Administration.TopologyActivationActionState.Finished;
		}
	}

	public void Abort()
	{
		if (State != Microsoft.Office.Server.Search.Administration.TopologyActivationActionState.Finished && State != Microsoft.Office.Server.Search.Administration.TopologyActivationActionState.Aborted)
		{
			State = Microsoft.Office.Server.Search.Administration.TopologyActivationActionState.Aborted;
		}
	}

	internal void Refresh(Microsoft.Office.Server.Search.Administration.SearchApi.TopologyActivationActionInfo source)
	{
		id = source.id;
		name = source.name;
		topologyId = source.topologyId;
		state = (Microsoft.Office.Server.Search.Administration.TopologyActivationActionState)source.state;
		startedTime = source.startedTime;
		finishedTime = source.finishedTime;
	}
}
