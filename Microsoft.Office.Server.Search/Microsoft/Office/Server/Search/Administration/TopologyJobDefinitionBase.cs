using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

internal abstract class TopologyJobDefinitionBase : Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase
{
	[Persisted]
	private Microsoft.Office.Server.Search.Administration.TopologyTimerJobState state;

	public Microsoft.Office.Server.Search.Administration.TopologyTimerJobState State => state;

	public TopologyJobDefinitionBase()
	{
	}

	protected TopologyJobDefinitionBase(string name, string title, SearchServiceApplication application, SPServer server)
		: base(name, title, application, server)
	{
	}

	private void SetState(Microsoft.Office.Server.Search.Administration.TopologyTimerJobState state)
	{
		bool flag = true;
		while (flag)
		{
			try
			{
				Microsoft.Office.Server.Search.Administration.TopologyJobDefinitionBase topologyJobDefinitionBase = Clone() as Microsoft.Office.Server.Search.Administration.TopologyJobDefinitionBase;
				if (topologyJobDefinitionBase != null)
				{
					topologyJobDefinitionBase.state = state;
					if (state != Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Running && state != Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Scheduled)
					{
						topologyJobDefinitionBase.IsDisabled = true;
					}
					topologyJobDefinitionBase.Update();
				}
				flag = false;
			}
			catch (SPUpdatedConcurrencyException)
			{
				ULS.SendTraceTag(1684762934u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "{0}.SetState cought SPUpdatedConcurrencyException exception. Retrying", GetType().Name);
			}
		}
	}

	protected override void ReportError(string message, string stackTrace)
	{
		ULS.SendTraceTag(1684762935u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Topology timer job has failed. Timer job name: '{0}'. Error message: {1} Stack trace: {2}", base.Name, message, stackTrace);
		bool flag = true;
		while (flag)
		{
			try
			{
				Microsoft.Office.Server.Search.Administration.TopologyJobDefinitionBase topologyJobDefinitionBase = Clone() as Microsoft.Office.Server.Search.Administration.TopologyJobDefinitionBase;
				if (topologyJobDefinitionBase != null)
				{
					topologyJobDefinitionBase.state = Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Failed;
					topologyJobDefinitionBase.failureMessage = message;
					topologyJobDefinitionBase.exceptionStackTrace = stackTrace;
					topologyJobDefinitionBase.IsDisabled = true;
					topologyJobDefinitionBase.Update();
				}
				flag = false;
			}
			catch (SPUpdatedConcurrencyException)
			{
				ULS.SendTraceTag(1684762936u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "{0}.ReportError cought SPUpdatedConcurrencyException exception. Retrying", GetType().Name);
			}
		}
	}

	protected override void ExecuteTimerJob()
	{
	}

	protected abstract void ExecuteTopologyJob();

	public override void Execute(Guid targetInstanceId)
	{
		if (state != Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Scheduled && state != Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Running)
		{
			return;
		}
		try
		{
			SetState(Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Running);
			ExecuteTopologyJob();
			SetState(Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Finished);
		}
		catch (Exception ex)
		{
			ReportError(ex.Message, ex.StackTrace);
			throw;
		}
	}

	private SPRunningJob GetRunningJob()
	{
		SPRunningJob result = null;
		try
		{
			result = base.Service.RunningJobs.GetInstance(base.Id, base.Server.Name);
		}
		catch (ArgumentOutOfRangeException)
		{
		}
		return result;
	}

	protected static Microsoft.Office.Server.Search.Administration.TopologyTimerJobStatus GetStatus<T>(string name) where T : Microsoft.Office.Server.Search.Administration.TopologyJobDefinitionBase
	{
		Microsoft.Office.Server.Search.Administration.TopologyTimerJobStatus result = new Microsoft.Office.Server.Search.Administration.TopologyTimerJobStatus
		{
			state = Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Inactive
		};
		Microsoft.Office.Server.Search.Administration.TopologyJobDefinitionBase job = Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetJob<T>(name);
		if (job != null)
		{
			result.state = job.State;
			if (result.state == Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Running)
			{
				SPRunningJob runningJob = job.GetRunningJob();
				if (runningJob != null)
				{
					result.progress = runningJob.PercentageDone;
				}
			}
			else if (result.state == Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Failed)
			{
				result.failureMessage = job.FailureMessage;
			}
		}
		return result;
	}

	protected override void SetSchedule()
	{
		SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
		sPMinuteSchedule.Interval = 1;
		base.Schedule = sPMinuteSchedule;
	}

	protected static void EnsureJob<T>(SearchServiceApplication application, string name, CreateTimerJobDelegate<T> newTimerJobDelegate) where T : Microsoft.Office.Server.Search.Administration.TopologyJobDefinitionBase
	{
		T val = Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetJob<T>(name);
		if (val != null && (val.State == Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Finished || val.State == Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Failed))
		{
			val.Delete();
			val = null;
		}
		if (val == null)
		{
			ULS.SendTraceTag(1684762937u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Creating new {0} for SearchApplication '{1}'.", typeof(T).Name, application.Name);
			val = newTimerJobDelegate();
			val.state = Microsoft.Office.Server.Search.Administration.TopologyTimerJobState.Scheduled;
			val.SetSchedule();
			val.IsDisabled = false;
			val.Update(ensure: true);
		}
	}
}
