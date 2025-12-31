using System;
using System.Diagnostics;
using System.Threading;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal sealed class SearchTopologyActivationJobDefinition : SPJobDefinition
{
	private const int MaxUpdateRetry = 3;

	[Persisted]
	private Guid applicationId;

	[Persisted]
	private Guid topologyId;

	[Persisted]
	private bool jobExecuted;

	private SearchServiceApplication application;

	private SearchServiceApplication SearchApplication => application ?? (application = base.Farm.GetObject(applicationId) as SearchServiceApplication);

	public SearchTopologyActivationJobDefinition()
	{
	}

	public SearchTopologyActivationJobDefinition(SearchServiceApplication application, SPServer server, Guid topologyId)
		: base(GetJobName(application), SearchService.Service, server, SPJobLockType.None)
	{
		jobExecuted = false;
		applicationId = application.Id;
		this.topologyId = topologyId;
		base.Title = GetJobTitle(application);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData instance = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData.GetInstance(SearchApplication);
		instance.Clear();
	}

	public override void Execute(Guid contentDbId)
	{
		if (jobExecuted)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2472072u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Search Topology activation job was already marked as exectued. A timerservice crash might have restarted it. Skipping this execution.");
			return;
		}
		MarkJobAsExecuted();
		try
		{
			ClearException();
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = (Microsoft.Office.Server.Search.Administration.Topology.SearchTopology)SearchApplication.GetTopology(topologyId);
			searchTopology.RunActivate();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(919627u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology activation completed successfully.");
		}
		catch (Exception ex)
		{
			ReportException(ex.Message + " (at " + ex.StackTrace + ")");
		}
		try
		{
			RemoveJobDefinition();
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex4)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2478237u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "SearchTopologyActivationJobDefinition deletion within timer job failed. exception : " + ex4);
		}
	}

	public void DeleteJob()
	{
		Delete();
		Unprovision();
		Uncache();
	}

	public void MarkJobAsExecuted()
	{
		SearchServiceApplication.UpdateIgnoreSPUpdatedConcurrencyException("SearchTopologyActivationJobDefinition.Update : Updates jobExectued to true.", delegate
		{
			jobExecuted = true;
			Update();
		}, delegate
		{
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition searchTopologyActivationJobDefinition = Clone() as Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition;
			searchTopologyActivationJobDefinition.jobExecuted = true;
			searchTopologyActivationJobDefinition.Update();
		}, 3);
	}

	private void ClearException()
	{
		SearchServiceApplication.UpdateIgnoreSPUpdatedConcurrencyException("Trying to clear ActivationException before activating topology", delegate
		{
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData instance = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData.GetInstance(SearchApplication);
			instance.Clear();
		}, delegate
		{
			SearchServiceApplication searchServiceApplication = SearchApplication.Clone() as SearchServiceApplication;
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData instance = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData.GetInstance(searchServiceApplication);
			instance.Clear();
			SearchApplication.Uncache();
		}, 3);
	}

	private void ReportException(string exceptionMessage)
	{
		bool flag = false;
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		while (!flag)
		{
			try
			{
				Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData searchTopologyActivationExceptionData = (Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData)Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData.GetInstance(SearchApplication).Clone();
				searchTopologyActivationExceptionData.Message += exceptionMessage;
				searchTopologyActivationExceptionData.Update();
				flag = true;
			}
			catch (ThreadAbortException)
			{
			}
			catch (OutOfMemoryException)
			{
				throw;
			}
			catch (Exception ex3)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2478238u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "SearchTopologyActivationExceptionData updated failed. retrying. " + ex3);
				if (stopwatch.ElapsedMilliseconds > 1800000)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2478239u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, $"SearchTopologyActivationExceptionData updated failed. retrying timed-out. topology activation exception message: {exceptionMessage} will not be sent to the caller due to an error: {ex3}");
					break;
				}
				Thread.Sleep(10000);
			}
		}
	}

	public static string GetJobName(SearchServiceApplication application)
	{
		return "SearchTopologyActivationJob-" + application.Id;
	}

	public static string GetJobTitle(SearchServiceApplication application)
	{
		return "Search Topology Activation Timer Job - " + application.Name;
	}

	private void RemoveJobDefinition()
	{
		bool flag = false;
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		while (!flag)
		{
			try
			{
				Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition activationJob = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager.GetActivationJob(GetJobName(SearchApplication));
				if (activationJob != null)
				{
					activationJob.DeleteJob();
				}
				flag = true;
			}
			catch (ThreadAbortException)
			{
			}
			catch (OutOfMemoryException)
			{
				throw;
			}
			catch (Exception arg)
			{
				if (stopwatch.ElapsedMilliseconds > 3600000)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2478240u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, $" SearchTopologyActivationJobDefinition deletion failed for SSA {SearchApplication.ApplicationName}. If Topology activation hangs, might need to restart the Timer service manually. Exception: {arg}");
					Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(4030986u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologyActivationJobDeleteFail, SearchApplication.ApplicationName);
					ReportException($" SearchTopologyActivationJobDefinition deletion failed for SSA {SearchApplication.ApplicationName}. If Topology activation hangs, might need to restart the Timer service manually.");
					break;
				}
				Thread.Sleep(10000);
			}
		}
	}
}
