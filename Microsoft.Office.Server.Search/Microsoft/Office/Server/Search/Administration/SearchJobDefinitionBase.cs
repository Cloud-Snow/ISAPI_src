using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

internal abstract class SearchJobDefinitionBase : SPJobDefinition
{
	protected delegate T CreateTimerJobDelegate<T>();

	[Persisted]
	protected string failureMessage;

	[Persisted]
	protected string exceptionStackTrace;

	[Persisted]
	protected Guid applicationId;

	private SearchServiceApplication searchApplication;

	public string FailureMessage => failureMessage;

	public string ExceptionStackTrace => exceptionStackTrace;

	protected SearchServiceApplication SearchApplication
	{
		get
		{
			if (searchApplication == null)
			{
				searchApplication = base.Farm.GetObject(applicationId) as SearchServiceApplication;
			}
			return searchApplication;
		}
	}

	public SearchJobDefinitionBase()
	{
	}

	protected SearchJobDefinitionBase(string name, string localizedName, SearchServiceApplication application, SPServer server, SPJobLockType lockType = SPJobLockType.None)
		: base(name, SearchService.Service, server, lockType)
	{
		if (application == null)
		{
			throw new ArgumentNullException("application");
		}
		applicationId = application.Id;
		base.Title = localizedName;
	}

	protected virtual void ReportError(string message, string stackTrace)
	{
		failureMessage = message;
		exceptionStackTrace = stackTrace;
		ULS.SendTraceTag(1684760885u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Topology timer job has failed. Timer job name: '{0}'. Error message: {1}", base.Name, message);
	}

	protected abstract void SetSchedule();

	protected abstract void ExecuteTimerJob();

	public override void Execute(Guid targetInstanceId)
	{
		if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsPostSetupConfigurationRunning())
		{
			ExecuteTimerJob();
		}
	}

	public SPRunningJobStatus? GetRunningJobStatus()
	{
		foreach (SPRunningJob runningJob in SearchService.Service.RunningJobs)
		{
			if (object.Equals(runningJob.JobDefinitionId, base.Id))
			{
				return runningJob.Status;
			}
		}
		return null;
	}

	protected void ScheduleNow()
	{
		base.Schedule = new SPOneTimeSchedule(DateTime.Now);
		Update(ensure: true);
	}

	protected static T GetJob<T>(string name) where T : Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase
	{
		return SearchService.Service.JobDefinitions.GetValue<T>(name);
	}

	protected static void EnsureSearchTimerJob<T>(SearchServiceApplication application, string name, CreateTimerJobDelegate<T> newTimerJobDelegate) where T : Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase
	{
		T job = GetJob<T>(name);
		if (job != null)
		{
			ULS.SendTraceTag(1684760886u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Search Timer job {0} for SearchApplication '{1}' alredy exists.", typeof(T).Name, application.Name);
		}
		else if (job == null)
		{
			ULS.SendTraceTag(1684760887u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Creating new Search Timer job {0} for SearchApplication '{1}'.", typeof(T).Name, application.Name);
			job = newTimerJobDelegate();
			job.SetSchedule();
			job.Update(ensure: true);
		}
	}

	protected static SPServer GetServer(SearchServiceApplication application)
	{
		SPServer result = null;
		if (application != null)
		{
			SearchServiceInstance searchServiceInstance = null;
			try
			{
				if (application.AdminComponent != null)
				{
					searchServiceInstance = application.AdminComponent.Server;
				}
			}
			catch (Exception)
			{
			}
			result = ((!(searchServiceInstance != null)) ? SPServer.Local : searchServiceInstance.Server);
		}
		return result;
	}
}
