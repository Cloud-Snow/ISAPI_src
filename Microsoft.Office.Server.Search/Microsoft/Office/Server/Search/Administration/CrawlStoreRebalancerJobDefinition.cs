using System;
using System.Collections.Generic;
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

[Guid("F1B1F912-0C35-4394-8B5A-AB85B6EE671F")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class CrawlStoreRebalancerJobDefinition : Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase
{
	private TimeSpan maximumPauseStartWait;

	private TimeSpan maximumDeleteMovesWait;

	private int maximumRetries;

	private DateTime lastDeleteJobPrepStageTransition;

	private int moveFailuresThisExecution;

	private DateTime lastPartitionInfoRefresh;

	private TimeSpan partitionInfoRefreshInterval;

	public static string MaximumRetries => "MaximumRepartitioningRetries";

	public static int DefaultMaximumRetries => 20;

	public static string PauseStartWaitIntervalInSeconds => "PauseStartWaitIntervalInSeconds";

	public static int DefaultPauseStartWaitIntervalInSeconds => 60;

	public static int QueueUpdateSleepIntervalInMillis => 2000;

	public static string DeleteMovesWaitIntervalInSeconds => "DeleteMovesWaitIntervalInSeconds";

	public static int DefaultDeleteMovesWaitIntervalInSeconds => 300;

	public static string RefreshIntervalPropertyName => "CrawlDatabasePartitionInfoRefreshIntervalInMinutes";

	public static int DefaultRefreshIntervalInMinutes => 1440;

	public override string DisplayName => string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TimerJob_CrawlStoreRebalancer_TitleFormatString), base.SearchApplication.DisplayName);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TimerJob_CrawlStoreRebalancer_Description);

	public CrawlStoreRebalancerJobDefinition()
	{
	}

	public CrawlStoreRebalancerJobDefinition(SearchServiceApplication application)
		: base(GetJobName(application), GetJobTitle(application), application, Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetServer(application))
	{
		if (application == null)
		{
			throw new ArgumentNullException("application");
		}
		applicationId = application.Id;
		maximumPauseStartWait = new TimeSpan(0, 0, DefaultPauseStartWaitIntervalInSeconds);
		maximumDeleteMovesWait = new TimeSpan(0, 0, DefaultDeleteMovesWaitIntervalInSeconds);
		maximumRetries = DefaultMaximumRetries;
		lastDeleteJobPrepStageTransition = DateTime.MinValue;
		moveFailuresThisExecution = 0;
		lastPartitionInfoRefresh = DateTime.MinValue;
		partitionInfoRefreshInterval = new TimeSpan(0, DefaultRefreshIntervalInMinutes, 0);
	}

	public static Microsoft.Office.Server.Search.Administration.CrawlStoreRebalancerJobDefinition GetJob(SearchServiceApplication application)
	{
		return Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetJob<Microsoft.Office.Server.Search.Administration.CrawlStoreRebalancerJobDefinition>(GetJobName(application));
	}

	private static string GetJobName(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.TimerJob_CrawlStoreRebalancer_TitleFormatString), new object[1] { application.Id.ToString() });
	}

	private static string GetJobTitle(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TimerJob_CrawlStoreRebalancer_TitleFormatString), new object[1] { application.DisplayName });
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

	public static void EnsureJob(SearchServiceApplication application)
	{
		Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.EnsureSearchTimerJob(application, GetJobName(application), () => new Microsoft.Office.Server.Search.Administration.CrawlStoreRebalancerJobDefinition(application));
	}

	public static void DeleteJob(SearchServiceApplication application)
	{
		Microsoft.Office.Server.Search.Administration.CrawlStoreRebalancerJobDefinition job = GetJob(application);
		if (job != null)
		{
			job.Delete();
		}
	}

	public override void Execute(Guid targetInstanceId)
	{
		try
		{
			ExecuteCanThrow(targetInstanceId);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2232527u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0} (crawl store rebalancer) timer job failed due to an exception: {1}", base.Title, ex.ToString());
		}
	}

	private void ExecuteCanThrow(Guid targetInstanceId)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsPostSetupConfigurationRunning())
		{
			ULS.SendTraceTag(919751u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.Execute: Cannot run.  Post setup configuration is running.");
			return;
		}
		if (base.SearchApplication == null)
		{
			ULS.SendTraceTag(919752u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.Execute: Cannot run.  Search application '{0}' was not found.", applicationId.ToString());
			return;
		}
		if (base.SearchApplication.Status != SPObjectStatus.Online)
		{
			ULS.SendTraceTag(1955712u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.Execute: Cannot run.  Search application '{0}' is not online.", applicationId.ToString());
			return;
		}
		int propertyWriteDefaultIfNotFound = Microsoft.Office.Server.Search.Administration.RebalancerUtil.GetPropertyWriteDefaultIfNotFound(base.SearchApplication, PauseStartWaitIntervalInSeconds, DefaultPauseStartWaitIntervalInSeconds);
		maximumPauseStartWait = new TimeSpan(0, 0, propertyWriteDefaultIfNotFound);
		int propertyWriteDefaultIfNotFound2 = Microsoft.Office.Server.Search.Administration.RebalancerUtil.GetPropertyWriteDefaultIfNotFound(base.SearchApplication, DeleteMovesWaitIntervalInSeconds, DefaultDeleteMovesWaitIntervalInSeconds);
		maximumDeleteMovesWait = new TimeSpan(0, 0, propertyWriteDefaultIfNotFound2);
		maximumRetries = Microsoft.Office.Server.Search.Administration.RebalancerUtil.GetPropertyWriteDefaultIfNotFound(base.SearchApplication, MaximumRetries, DefaultMaximumRetries);
		int propertyWriteDefaultIfNotFound3 = Microsoft.Office.Server.Search.Administration.RebalancerUtil.GetPropertyWriteDefaultIfNotFound(base.SearchApplication, RefreshIntervalPropertyName, DefaultRefreshIntervalInMinutes);
		partitionInfoRefreshInterval = new TimeSpan(0, propertyWriteDefaultIfNotFound3, 0);
		ULS.SendTraceTag(919754u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "CrawlStoreRebalancerJobDefinition.Execute: Execution started for Search application '{0}'.", base.SearchApplication.DisplayName);
		Microsoft.Office.Server.Search.Administration.PartitionChangeController partitionChangeController = new Microsoft.Office.Server.Search.Administration.PartitionChangeController(base.SearchApplication);
		if (partitionChangeController.GetChangeType() == PartitionChangeType.Move)
		{
			ExecutePartitionMove(partitionChangeController);
			return;
		}
		lastDeleteJobPrepStageTransition = DateTime.MinValue;
		SearchServiceApplication searchServiceApplication = base.SearchApplication.Clone() as SearchServiceApplication;
		if (partitionChangeController.GetChangeType() == PartitionChangeType.None && (searchServiceApplication.ApplicationState & 0xC) != 0)
		{
			Thread.Sleep(10000);
			searchServiceApplication = base.SearchApplication.Clone() as SearchServiceApplication;
			int num = searchServiceApplication.ApplicationState & 0xC;
			if (partitionChangeController.GetChangeType() == PartitionChangeType.None && (num & 0xC) != 0)
			{
				ULS.SendTraceTag(1848715u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "Resetting SSA state because there is no partition change registered. Assuming the calling process got killed. Application '{0}', state {1}", base.SearchApplication.DisplayName, num);
				if ((num & 4) != 0)
				{
					searchServiceApplication.ResetApplicationState(Microsoft.Office.Server.Search.Administration.SearchApplicationState.Rebalance);
				}
				if ((num & 8) != 0)
				{
					searchServiceApplication.ResetApplicationState(Microsoft.Office.Server.Search.Administration.SearchApplicationState.MovePartitions);
				}
			}
		}
		Dictionary<int, List<Microsoft.Office.Server.Search.Administration.PartitionSplitState>> dictionary = new Dictionary<int, List<Microsoft.Office.Server.Search.Administration.PartitionSplitState>>();
		Microsoft.Office.Server.Search.Administration.PartitionSplitStateAccessor partitionSplitStateAccessor = new Microsoft.Office.Server.Search.Administration.PartitionSplitStateAccessor(base.SearchApplication);
		List<Microsoft.Office.Server.Search.Administration.PartitionSplitState> partitionSplitStates = partitionSplitStateAccessor.GetPartitionSplitStates();
		bool flag = false;
		if (partitionSplitStates.Count > 0)
		{
			flag = true;
			foreach (Microsoft.Office.Server.Search.Administration.PartitionSplitState item in partitionSplitStates)
			{
				if (!dictionary.ContainsKey(item.MasterPartitionID))
				{
					ULS.SendTraceTag(919756u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.Execute: Found an incompletely split master partition ID {0} on SSA {1}.  Will attempt to resume splitting.", item.MasterPartitionID, base.SearchApplication.DisplayName);
					dictionary.Add(item.MasterPartitionID, new List<Microsoft.Office.Server.Search.Administration.PartitionSplitState>());
				}
				dictionary[item.MasterPartitionID].Add(item);
			}
		}
		if (!flag)
		{
			if (DateTime.UtcNow - lastPartitionInfoRefresh < partitionInfoRefreshInterval)
			{
				ULS.SendTraceTag(1110557u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "CrawlStoreRebalancerJobDefinition.Execute: We didn't recalculate partition sizes this time because we recently calculated them at {0}. We're stopping execution. Next recalculation time: {1}", lastPartitionInfoRefresh.ToLocalTime().ToString(), lastPartitionInfoRefresh.Add(partitionInfoRefreshInterval).ToLocalTime().ToString());
				return;
			}
			Microsoft.Office.Server.Search.Administration.CrawlDatabaseInfoAccessor.RefreshCrawlDatabaseInfo(base.SearchApplication);
			lastPartitionInfoRefresh = DateTime.UtcNow;
			Microsoft.Office.Server.Search.Administration.CrawlDatabaseInfoAccessor crawlDatabaseInfoAccessor = new Microsoft.Office.Server.Search.Administration.CrawlDatabaseInfoAccessor(base.SearchApplication);
			Dictionary<Guid, CrawlDatabaseInfo> crawlDatabaseInfo = crawlDatabaseInfoAccessor.GetCrawlDatabaseInfo();
			int propertyWriteDefaultIfNotFound4 = Microsoft.Office.Server.Search.Administration.RebalancerUtil.GetPropertyWriteDefaultIfNotFound(base.SearchApplication, Microsoft.Office.Server.Search.Administration.Splitter.SplitThresholdPropertyName, Microsoft.Office.Server.Search.Administration.Splitter.DefaultSplitThreshold);
			Microsoft.Office.Server.Search.Administration.Splitter splitter = new Microsoft.Office.Server.Search.Administration.Splitter(base.SearchApplication, propertyWriteDefaultIfNotFound4);
			List<CrawlDatabaseInfo> crawlDatabases = new List<CrawlDatabaseInfo>(crawlDatabaseInfo.Values);
			dictionary = splitter.GetPartitionSplits(crawlDatabases);
			if (dictionary.Count == 0)
			{
				ULS.SendTraceTag(919759u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "CrawlStoreRebalancerJobDefinition.Execute: No partitions on SSA {0} require split. Stopping.", base.SearchApplication.DisplayName);
				if (partitionChangeController.GetChangeType() == PartitionChangeType.Split)
				{
					partitionChangeController.EndPartitionChange(PartitionChangeType.Split, remountCrawlComponents: false);
				}
				return;
			}
		}
		lastPartitionInfoRefresh = DateTime.MinValue;
		if (partitionChangeController.GetChangeType() != PartitionChangeType.Split && !partitionChangeController.RegisterPartitionChange(PartitionChangeType.Split, 0, out var text).HasValue)
		{
			ULS.SendTraceTag(919760u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.Execute: Could not register partition split on SSA {0} for the following reason: {1}", base.SearchApplication.DisplayName, text);
			return;
		}
		if (!partitionChangeController.IsPausedForRefactoring() && !partitionChangeController.PauseForRefactoring(out failureMessage))
		{
			ULS.SendTraceTag(919761u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.ExecutePartitionMove: Could not pause SSA {0} for the following reason: '{1}'  Will retry next timer job execution.", base.SearchApplication.DisplayName);
			return;
		}
		if (!flag)
		{
			try
			{
				foreach (List<Microsoft.Office.Server.Search.Administration.PartitionSplitState> value2 in dictionary.Values)
				{
					partitionSplitStateAccessor.SetPartitionSplitStates(value2);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(919762u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.Execute: Failed to persist split state due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex.Message, ex.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex));
				try
				{
					partitionChangeController.EndPartitionChange(PartitionChangeType.Split, remountCrawlComponents: false);
					foreach (int key2 in dictionary.Keys)
					{
						partitionSplitStateAccessor.ClearPartitionSplitState(key2);
					}
					return;
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(919763u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.Execute: Persisted partition states are inconsistent!  Failed to clean split state due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex2.Message, ex2.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex2));
					return;
				}
			}
		}
		if (partitionChangeController.GetChangeType() != PartitionChangeType.Split)
		{
			ULS.SendTraceTag(919764u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.Execute: Expected controller to have registered a partition split.  Aborting execution on SSA {0}", base.SearchApplication.DisplayName);
			return;
		}
		if (!partitionChangeController.IsPausedForRefactoring())
		{
			ULS.SendTraceTag(919765u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.Execute: Expected to be paused for refactoring but we are not.  Aborting execution on SSA {0}", base.SearchApplication.DisplayName);
			return;
		}
		if (dictionary.Count == 0)
		{
			ULS.SendTraceTag(919766u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.Execute: Expected to have partition splits to execute but we do not.  Allowing job to finish to clear state tables.", base.SearchApplication.DisplayName);
		}
		int num2 = 0;
		Microsoft.Office.Server.Search.Administration.PartitionSplitExecutor partitionSplitExecutor = new Microsoft.Office.Server.Search.Administration.PartitionSplitExecutor(base.SearchApplication);
		foreach (KeyValuePair<int, List<Microsoft.Office.Server.Search.Administration.PartitionSplitState>> item2 in dictionary)
		{
			int key = item2.Key;
			List<Microsoft.Office.Server.Search.Administration.PartitionSplitState> value = item2.Value;
			int num3 = 0;
			while (!partitionSplitExecutor.SplitMasterPartition(key, value))
			{
				num3++;
				if (maximumRetries > 0 && num3 > maximumRetries)
				{
					ULS.SendTraceTag(1955713u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.Execute: Exceeded maximum number of retries ({0}) for a partition split.  Failing job.", maximumRetries);
					throw new InvalidOperationException($"Exceeded maximum number of retries ({maximumRetries}) for a partition split.");
				}
				ULS.SendTraceTag(919767u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.Execute: Split failed for master partition {0}.  Retry attempt {1}", key, num3);
			}
			num2++;
			int num4 = (int)((double)num2 / (double)dictionary.Count * 100.0);
			if (num4 > 100)
			{
				num4 = 100;
			}
			UpdateProgress(num4);
		}
		partitionChangeController.EndPartitionChange(PartitionChangeType.Split, remountCrawlComponents: true);
		UpdateProgress(100);
		Microsoft.Office.Server.Search.Administration.CrawlDatabaseInfoAccessor.RefreshCrawlDatabaseInfo(base.SearchApplication);
		ULS.SendTraceTag(919768u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.Execute: Execution finished for SearchApplication '{0}'.", base.SearchApplication.DisplayName);
	}

	protected override void ExecuteTimerJob()
	{
	}

	protected override void SetSchedule()
	{
		SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
		sPMinuteSchedule.Interval = 1;
		base.Schedule = sPMinuteSchedule;
	}

	protected override void ReportError(string message, string stackTrace)
	{
		ULS.SendTraceTag(919770u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Partition split timer job failed. Timer job name: {0}  Error message: {1}  Stack trace: {2}", base.Name, message, stackTrace);
	}

	private void ExecutePartitionMove(Microsoft.Office.Server.Search.Administration.PartitionChangeController controller)
	{
		ULS.SendTraceTag(919771u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.ExecutePartitionMove: Found registered partition move for SSA {0}", base.SearchApplication.DisplayName);
		Microsoft.Office.Server.Search.Administration.PartitionMoveJobState changeState = (Microsoft.Office.Server.Search.Administration.PartitionMoveJobState)controller.GetChangeState(PartitionChangeType.Move);
		if (changeState == Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.WaitingForDeleteJob)
		{
			if (controller.IsPausedForRefactoring())
			{
				if (lastDeleteJobPrepStageTransition == DateTime.MinValue)
				{
					lastDeleteJobPrepStageTransition = DateTime.UtcNow;
					return;
				}
				TimeSpan timeSpan = DateTime.UtcNow - lastDeleteJobPrepStageTransition;
				if (timeSpan > maximumDeleteMovesWait)
				{
					ULS.SendTraceTag(2146338u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.ExecutePartitionMove: Exceeded maximum wait time {0} for delete partition moves to be persisted. Actual wait time: {1}", maximumDeleteMovesWait.ToString(), timeSpan.ToString());
					Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor partitionMoveStateAccessor = new Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor(base.SearchApplication);
					partitionMoveStateAccessor.ClearPartitionMoveState();
					controller.EndPartitionChange(PartitionChangeType.Move, remountCrawlComponents: false);
					lastDeleteJobPrepStageTransition = DateTime.MinValue;
				}
			}
			else if (!controller.IsPausingForRefactoring())
			{
				if (lastDeleteJobPrepStageTransition == DateTime.MinValue)
				{
					lastDeleteJobPrepStageTransition = DateTime.UtcNow;
					return;
				}
				TimeSpan timeSpan2 = DateTime.UtcNow - lastDeleteJobPrepStageTransition;
				if (timeSpan2 > maximumPauseStartWait)
				{
					ULS.SendTraceTag(2146339u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.ExecutePartitionMove: Exceeded maximum wait time {0} for the pause to be started. Actual wait time: {1}", maximumPauseStartWait.ToString(), timeSpan2.ToString());
					Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor partitionMoveStateAccessor2 = new Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor(base.SearchApplication);
					partitionMoveStateAccessor2.ClearPartitionMoveState();
					controller.EndPartitionChange(PartitionChangeType.Move, remountCrawlComponents: false);
					lastDeleteJobPrepStageTransition = DateTime.MinValue;
				}
			}
			else
			{
				lastDeleteJobPrepStageTransition = DateTime.MinValue;
			}
			return;
		}
		lastDeleteJobPrepStageTransition = DateTime.MinValue;
		if (changeState == Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.WaitingForJob)
		{
			if (!controller.IsPausedForRefactoring() && !controller.PauseForRefactoring(out var _))
			{
				ULS.SendTraceTag(919772u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.ExecutePartitionMove: Could not pause SSA {0} for the following reason: '{1}'  Will retry next timer job execution.", base.SearchApplication.DisplayName);
				return;
			}
			GenerateAndPersistPartitionMovesForRebalancing();
			controller.SetChangeState(PartitionChangeType.Move, 2);
		}
		Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItemQueue queue = Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItemQueue.GetQueue(base.SearchApplication);
		if (queue == null)
		{
			ULS.SendTraceTag(919773u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.ExecutePartitionMove: Queue is null.  Aborting execution on SSA {0}", base.SearchApplication.DisplayName);
			return;
		}
		Interlocked.Exchange(ref moveFailuresThisExecution, 0);
		while (IsPartitionMoveJobIncomplete())
		{
			if (moveFailuresThisExecution > maximumRetries)
			{
				ULS.SendTraceTag(1955714u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.ExecutePartitionMove: Exceeded maximum number of retries ({0}) for a partition move.  Failing job.", maximumRetries);
				throw new InvalidOperationException($"Exceeded maximum number of retries ({maximumRetries}) for a partition ExecutePartitionMove.");
			}
			UpdatePartitionMoveJobState();
			Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItem partitionMoveWorkItem = null;
			try
			{
				partitionMoveWorkItem = queue.GetNextWorkItem();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(919774u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.ExecutePartitionMove: Failed to get next work item from queue due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex.Message, ex.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex));
			}
			if (partitionMoveWorkItem != null)
			{
				bool flag = true;
				int num = 0;
				while (flag)
				{
					try
					{
						WaitCallback callBack = RunExecutor;
						ThreadPool.QueueUserWorkItem(callBack, partitionMoveWorkItem);
						flag = false;
					}
					catch (Exception ex2)
					{
						num++;
						ULS.SendTraceTag(919775u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.ExecutePartitionMove: Failed to get enqueue next work item in thread pool on attempt {0} due to exception '{1}'. Stack trace '{2}' Additional information: '{3}'", num, ex2.Message, ex2.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex2));
					}
				}
			}
			UpdateProgress(GetPercentProgress());
			Thread.Sleep(QueueUpdateSleepIntervalInMillis);
		}
		Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor partitionMoveStateAccessor3 = new Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor(base.SearchApplication);
		bool flag2 = true;
		int num2 = 0;
		while (flag2)
		{
			try
			{
				partitionMoveStateAccessor3.ClearPartitionMoveState();
				flag2 = false;
			}
			catch (Exception ex3)
			{
				num2++;
				ULS.SendTraceTag(919776u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.ExecutePartitionMove: Failed to clear partition move states on attempt {0} due to exception '{1}'. Stack trace '{2}' Additional information: '{3}'", num2, ex3.Message, ex3.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex3));
			}
		}
		controller.EndPartitionChange(PartitionChangeType.Move, remountCrawlComponents: true);
		UpdateProgress(100);
		Microsoft.Office.Server.Search.Administration.CrawlDatabaseInfoAccessor.RefreshCrawlDatabaseInfo(base.SearchApplication);
	}

	private void GenerateAndPersistPartitionMovesForRebalancing()
	{
		CrawlLog crawlLog = new CrawlLog(base.SearchApplication);
		Dictionary<Guid, CrawlDatabaseInfo> crawlDatabaseInfo = crawlLog.GetCrawlDatabaseInfo();
		List<CrawlDatabaseInfo> crawlDatabases = new List<CrawlDatabaseInfo>(crawlDatabaseInfo.Values);
		Microsoft.Office.Server.Search.Administration.RebalancerConfiguration config = Microsoft.Office.Server.Search.Administration.RebalancerConfiguration.ReadFromRegistry(base.SearchApplication);
		Microsoft.Office.Server.Search.Administration.Rebalancer rebalancer = new Microsoft.Office.Server.Search.Administration.Rebalancer(base.SearchApplication, config);
		List<Microsoft.Office.Server.Search.Administration.PartitionMove> partitionMoveStates = rebalancer.Rebalance(crawlDatabases);
		Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor partitionMoveStateAccessor = new Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor(base.SearchApplication);
		try
		{
			partitionMoveStateAccessor.SetPartitionMoveStates(partitionMoveStates);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(919777u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.GenerateAndPersistPartitionMovesForRebalancing: Failed to persist move state due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex.Message, ex.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex));
			try
			{
				partitionMoveStateAccessor.ClearPartitionMoveState();
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(919778u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.GenerateAndPersistPartitionMovesForRebalancing: Persisted partition states are inconsistent!  Failed to clean move state due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex2.Message, ex2.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex2));
				throw ex2;
			}
			throw ex;
		}
	}

	private void UpdatePartitionMoveJobState()
	{
		Microsoft.Office.Server.Search.Administration.PartitionChangeController partitionChangeController = new Microsoft.Office.Server.Search.Administration.PartitionChangeController(base.SearchApplication);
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
			ULS.SendTraceTag(919779u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.UpdatePartitionMoveJobState: Update failed.  Failed to get change state state due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex.Message, ex.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex));
			return;
		}
		Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor partitionMoveStateAccessor = new Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor(base.SearchApplication);
		List<Microsoft.Office.Server.Search.Administration.PartitionMove> list = new List<Microsoft.Office.Server.Search.Administration.PartitionMove>();
		try
		{
			list = partitionMoveStateAccessor.GetPartitionMoveStates();
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(921600u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.UpdatePartitionMoveJobState: Update failed.  Failed to read move states state due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex2.Message, ex2.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex2));
			return;
		}
		bool flag = true;
		foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item in list)
		{
			switch (partitionMoveJobState)
			{
			case Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.Executing:
				if (item.Location != Microsoft.Office.Server.Search.Administration.PartitionLocation.Destination || item.CurrentWorkItemStatus.State != Microsoft.Office.Server.Search.Administration.WorkItemState.Complete || item.CurrentWorkItemType != Microsoft.Office.Server.Search.Administration.WorkItemType.DeleteFromSource)
				{
					flag = false;
				}
				break;
			case Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.Stopping:
				if ((item.Location != Microsoft.Office.Server.Search.Administration.PartitionLocation.Source || item.CurrentWorkItemStatus.State != Microsoft.Office.Server.Search.Administration.WorkItemState.Complete || item.CurrentWorkItemType != Microsoft.Office.Server.Search.Administration.WorkItemType.None) && (item.Location != Microsoft.Office.Server.Search.Administration.PartitionLocation.Destination || item.CurrentWorkItemStatus.State != Microsoft.Office.Server.Search.Administration.WorkItemState.Complete || item.CurrentWorkItemType != Microsoft.Office.Server.Search.Administration.WorkItemType.DeleteFromSource))
				{
					flag = false;
					goto end_IL_016c;
				}
				break;
			}
			continue;
			end_IL_016c:
			break;
		}
		if (flag)
		{
			try
			{
				partitionChangeController.SetChangeState(PartitionChangeType.Move, 4);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(921601u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.UpdatePartitionMoveJobState: Failed to update job state due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex3.Message, ex3.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex3));
			}
		}
	}

	private bool IsPartitionMoveJobIncomplete()
	{
		Microsoft.Office.Server.Search.Administration.PartitionChangeController partitionChangeController = new Microsoft.Office.Server.Search.Administration.PartitionChangeController(base.SearchApplication);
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
			ULS.SendTraceTag(921602u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.IsPartitionMoveJobIncomplete: Failed to get change state state due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex.Message, ex.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex));
			return false;
		}
		if (partitionMoveJobState == Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.Complete)
		{
			return false;
		}
		return true;
	}

	private int GetPercentProgress()
	{
		Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor partitionMoveStateAccessor = new Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor(base.SearchApplication);
		int num = 0;
		try
		{
			List<Microsoft.Office.Server.Search.Administration.PartitionMove> partitionMoveStates = partitionMoveStateAccessor.GetPartitionMoveStates();
			int num2 = 0;
			int num3 = 0;
			foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item in partitionMoveStates)
			{
				num2 += item.DocumentCount;
				if (item.CurrentWorkItemStatus.State == Microsoft.Office.Server.Search.Administration.WorkItemState.Complete)
				{
					num3 += item.DocumentCount;
				}
			}
			num = (int)((double)num3 / (double)num2);
			if (num > 100)
			{
				num = 100;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(921603u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.GetPercentProgress: Failed to read move states due to exception '{0}'. Stack trace '{1}' Additional information: '{2}'", ex.Message, ex.StackTrace, Microsoft.Office.Server.Search.Administration.SqlExceptionReader.GetSqlErrorsAsString(ex));
		}
		return num;
	}

	public void RunExecutor(object o)
	{
		if (o == null)
		{
			ULS.SendTraceTag(921604u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.RunExecutor: Supplied object is null.");
			return;
		}
		if (!(o is Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItem workItem))
		{
			ULS.SendTraceTag(921605u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CrawlStoreRebalancerJobDefinition.RunExecutor: Supplied object is not a PartitionMoveWorkItem.");
			return;
		}
		Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItemExecutor partitionMoveWorkItemExecutor = new Microsoft.Office.Server.Search.Administration.PartitionMoveWorkItemExecutor(base.SearchApplication, workItem);
		if (partitionMoveWorkItemExecutor.Execute())
		{
			ULS.SendTraceTag(921606u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.RunExecutor: Executor succeeded.");
			return;
		}
		ULS.SendTraceTag(921607u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.RunExecutor: Executor failed.");
		Interlocked.Increment(ref moveFailuresThisExecution);
		if (moveFailuresThisExecution > maximumRetries)
		{
			ULS.SendTraceTag(1955715u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CrawlStoreRebalancerJobDefinition.RunExecutor: Maximum number of failures ({0}) exceeded. Should throw the next time we try to dequeue a work item.", maximumRetries);
		}
	}
}
