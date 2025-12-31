using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("3703F286-12B4-436a-9F23-54D38B4CEE65")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class RefactoringJobDefinition : SPJobDefinition
{
	private class BatchStatus
	{
		public SearchServiceApplication searchApp;

		public Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchInfo batchInfo;

		public Microsoft.Office.Server.Search.Administration.RefactoringTask task;

		public ManualResetEvent finishedEvent;

		public bool started;

		public bool finished;

		public bool failed;

		public DateTime lastHeartbeat;

		public BatchStatus(SearchServiceApplication searchApp, Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchInfo batchInfo)
		{
			this.searchApp = searchApp;
			this.batchInfo = batchInfo;
			finishedEvent = new ManualResetEvent(initialState: false);
		}

		public void Reset()
		{
			started = false;
			finished = false;
			failed = false;
			finishedEvent.Reset();
		}
	}

	private const int TaskBatchHeartbeatPeriod = 60000;

	[Persisted]
	private Guid applicationId = Guid.Empty;

	private SearchServiceApplication searchApplication;

	private Dictionary<int, Microsoft.Office.Server.Search.Administration.RefactoringTask> tasksCache;

	private SearchServiceApplication SearchApplication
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

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RefactoringTimerJobDescription);

	public override string DisplayName
	{
		get
		{
			SearchServiceApplication application = base.Farm.GetObject(applicationId) as SearchServiceApplication;
			return GetJobTitle(application, base.Server);
		}
	}

	public RefactoringJobDefinition()
	{
	}

	public RefactoringJobDefinition(SearchServiceApplication application, SPServer server)
		: base(GetJobName(application, server), SearchService.Service, server, SPJobLockType.None)
	{
		applicationId = application.Id;
	}

	private static string GetJobName(SearchServiceApplication application, SPServer server)
	{
		return string.Format(CultureInfo.InvariantCulture, "RefactoringJob-{0}-{1}", new object[2]
		{
			application.Id.ToString(),
			server.Name
		});
	}

	private static string GetJobTitle(SearchServiceApplication application, SPServer server)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RefactoringTimerJobName), new object[2]
		{
			(application != null) ? application.Name : string.Empty,
			server.Name
		});
	}

	public override void Execute(Guid targetInstanceId)
	{
		searchApplication = null;
		if (SearchApplication == null)
		{
			ULS.SendTraceTag(1684695096u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Deleting RefactoringTimerJob because search application {0} has been deleted.", applicationId.ToString());
			Delete();
			return;
		}
		ULS.SendTraceTag(1684695097u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "RefactoringTimerJob for SearchApplication '{0}' started.", SearchApplication.Name);
		SortedList<int, BatchStatus> batches = new SortedList<int, BatchStatus>();
		SynchronizeBatches(ref batches);
		while (batches.Count > 0)
		{
			List<WaitHandle> list = new List<WaitHandle>();
			foreach (BatchStatus value in batches.Values)
			{
				if (!value.started)
				{
					if (!ThreadPool.QueueUserWorkItem(ThreadFunc, value))
					{
						continue;
					}
					value.started = true;
					value.lastHeartbeat = DateTime.Now;
				}
				list.Add(value.finishedEvent);
			}
			if (batches.Count < 10)
			{
				WaitHandle.WaitAny(list.ToArray(), 1000, exitContext: false);
			}
			else
			{
				WaitHandle.WaitAny(list.ToArray(), 60000, exitContext: false);
			}
			SynchronizeBatches(ref batches);
			if (batches.Count == 0)
			{
				Thread.Sleep(2000);
				SynchronizeBatches(ref batches);
			}
		}
		Delete();
	}

	private Microsoft.Office.Server.Search.Administration.RefactoringTask GetTask(int taskId)
	{
		Microsoft.Office.Server.Search.Administration.RefactoringTask value = null;
		if (tasksCache == null)
		{
			tasksCache = new Dictionary<int, Microsoft.Office.Server.Search.Administration.RefactoringTask>();
		}
		if (!tasksCache.TryGetValue(taskId, out value))
		{
			value = new Microsoft.Office.Server.Search.Administration.RefactoringTask(SearchApplication, taskId);
			tasksCache.Add(taskId, value);
		}
		return value;
	}

	private void SynchronizeBatches(ref SortedList<int, BatchStatus> batches)
	{
		SortedList<int, BatchStatus> sortedList = new SortedList<int, BatchStatus>();
		List<Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchInfo> list = null;
		do
		{
			try
			{
				list = SearchApplication.SettingsSearchApi.GetActiveRefactoringTaskBatches(base.Server.Name, 10, 3);
			}
			catch (Exception exception)
			{
				if (!IsSoftError(exception))
				{
					throw;
				}
				list = null;
			}
		}
		while (list == null);
		DateTime now = DateTime.Now;
		foreach (Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchInfo item in list)
		{
			if (sortedList.ContainsKey(item.id))
			{
				ULS.SendTraceTag(1714843002u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "RefactoringTimerJob: GetActiveRefactoringTaskBatches returned multiple rows for the same batch.");
				continue;
			}
			if (batches.TryGetValue(item.id, out var value))
			{
				lock (value)
				{
					if (value.finished)
					{
						if (!value.failed || (value.failed && value.batchInfo.errorCount >= 3))
						{
							continue;
						}
						value.Reset();
					}
				}
			}
			else
			{
				value = new BatchStatus(SearchApplication, item);
				value.task = GetTask(item.taskId);
			}
			sortedList.Add(item.id, value);
			if (value.started && (now - value.lastHeartbeat).TotalMilliseconds >= 60000.0)
			{
				searchApplication.SettingsSearchApi.ReportRefactoringTaskBatch(value.batchInfo.id, Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchState.InProgress);
				value.lastHeartbeat = now;
			}
		}
		batches = sortedList;
	}

	private static void ThreadFunc(object batchStatusObject)
	{
		BatchStatus batchStatus = (BatchStatus)batchStatusObject;
		Exception ex = null;
		try
		{
			Microsoft.Office.Server.Search.Administration.RefactoringTaskExecutor refactoringTaskExecutor = Microsoft.Office.Server.Search.Administration.RefactoringTaskExecutor.CreateExecutor(batchStatus.searchApp, batchStatus.task);
			batchStatus.searchApp.SettingsSearchApi.ReportRefactoringTaskBatch(batchStatus.batchInfo.id, Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchState.InProgress);
			refactoringTaskExecutor.ExecuteBatch(batchStatus.batchInfo);
			batchStatus.searchApp.SettingsSearchApi.ReportRefactoringTaskBatch(batchStatus.batchInfo.id, Microsoft.Office.Server.Search.Administration.SearchApi.RefactoringTaskBatchState.Finished);
		}
		catch (Exception ex2)
		{
			ex = ex2;
		}
		if (ex != null)
		{
			try
			{
				if (!IsSoftError(ex))
				{
					batchStatus.searchApp.SettingsSearchApi.ReportRefactoringTaskBatchError(batchStatus.batchInfo.id, ex.Message);
				}
				ULS.SendTraceTag(1684695344u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "RefactoringTimerJob for Search Application {0}: error when executing batch {1}: {2}", batchStatus.searchApp.Name, batchStatus.batchInfo.id, ex.Message);
			}
			catch
			{
			}
		}
		try
		{
			lock (batchStatus)
			{
				batchStatus.finished = true;
				batchStatus.failed = ex != null;
				if (batchStatus.failed)
				{
					batchStatus.batchInfo.errorCount++;
				}
				batchStatus.finishedEvent.Set();
			}
		}
		catch
		{
		}
	}

	private static bool IsSoftError(Exception exception)
	{
		if (exception is SqlException ex)
		{
			return ex.Number == 1205;
		}
		return false;
	}

	public static Microsoft.Office.Server.Search.Administration.RefactoringJobDefinition GetJob(SearchServiceApplication application, SPServer server)
	{
		return SearchService.Service.JobDefinitions.GetValue<Microsoft.Office.Server.Search.Administration.RefactoringJobDefinition>(GetJobName(application, server));
	}

	public static void ScheduleOn(SearchServiceApplication application, SPServer server)
	{
		if (application == null)
		{
			throw new ArgumentNullException("application");
		}
		if (!(GetJob(application, server) != null))
		{
			ULS.SendTraceTag(1684695345u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Creating new RefactoringJobDefinition for SearchApplication '{0}' on '{0}'.", application.Name, server.Name);
			Microsoft.Office.Server.Search.Administration.RefactoringJobDefinition refactoringJobDefinition = new Microsoft.Office.Server.Search.Administration.RefactoringJobDefinition(application, server);
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 1;
			refactoringJobDefinition.Schedule = sPMinuteSchedule;
			refactoringJobDefinition.Update(ensure: true);
		}
	}
}
