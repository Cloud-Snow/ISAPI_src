using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Analytics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

public class LinksStoresRefactoring
{
	private delegate int StatisticsMethod(int[] stat, SqlSession session);

	private enum LinksStoreTaskMode
	{
		QueryLog,
		SearchAnalytics,
		SearchAnalyticsExistingOnly
	}

	private struct LinksStoreMoveDirection
	{
		public Guid fromLinksStoreId;

		public Guid toLinksStoreId;

		public LinksStoreMoveDirection(Guid from, Guid to)
		{
			fromLinksStoreId = from;
			toLinksStoreId = to;
		}
	}

	private class LinksStoreMoveTaskInfo
	{
		public Guid fromLinksStoreId;

		public Guid toLinksStoreId;

		public int bucketId;

		public LinksStoreMoveTaskInfo(Guid fromLinksStoreId, Guid toLinksStoreId, int BucketId)
		{
			this.fromLinksStoreId = fromLinksStoreId;
			this.toLinksStoreId = toLinksStoreId;
			bucketId = BucketId;
		}
	}

	private class BucketInfo
	{
		public int bucketId;

		public int stat;
	}

	private class BucketInfoComparer : IComparer<BucketInfo>
	{
		public int Compare(BucketInfo x, BucketInfo y)
		{
			if (x.stat > y.stat)
			{
				return -1;
			}
			if (x.stat < y.stat)
			{
				return 1;
			}
			return 0;
		}
	}

	private sealed class LinksStoreComparer : IEqualityComparer<LinksStore>
	{
		public bool Equals(LinksStore l1, LinksStore l2)
		{
			return l1.Id.Equals(l2.Id);
		}

		public int GetHashCode(LinksStore l)
		{
			return l.Id.GetHashCode();
		}
	}

	private enum SearchApiMode
	{
		SetSearchAppState,
		PauseSSA,
		ResumeSSA,
		IsPausedForLinkRepartitioning
	}

	protected const string LinksStoreQLogRefactoringActionName = "LinksStoreQLogRefactoring";

	protected const string LinksStoreQLogCleanupActionName = "LinksStoreQLogCleanup";

	protected const string LinksStoreSearchAnalyticsRefactoringActionName = "LinksStoreSearchAnalyticsRefactoring";

	protected const string LinksStoreSearchAnalyticsCleanupActionName = "LinksStoreSearchAnalyticsCleanup";

	private const string AnalysisEngineAgentName = "AnalysisEngineComponent";

	private SearchServiceApplication SearchApplication;

	private QueryLogSettings QueryLogSettings;

	private Microsoft.Office.Server.Search.Analytics.SearchAnalyticsSettings SASettings;

	private static bool IsQueryLogJobRunning()
	{
		SPFarm local = SPFarm.Local;
		SPJobDefinition instance = Microsoft.Office.Server.Search.Administration.QueryLogJobDefinition.GetInstance(local);
		if (instance != null)
		{
			SPService service = instance.Service;
			if (service != null)
			{
				foreach (SPRunningJob runningJob in service.RunningJobs)
				{
					if (object.Equals(runningJob.JobDefinitionId, instance.Id))
					{
						return true;
					}
				}
			}
		}
		return false;
	}

	public void RefactorLinksStores(SearchServiceApplication ssa, Guid newSearchTopologyId, LinksStore[] oldStores, LinksStore[] newStores)
	{
		if (ssa == null)
		{
			throw new ArgumentNullException("ssa");
		}
		ULS.SendTraceTag(1070033u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': Refactoring links stores.", ssa.Name);
		SearchApplication = ssa;
		QueryLogSettings = new QueryLogSettings(SearchApplication);
		SASettings = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsSettings(SearchApplication);
		SearchAnalyticsJob searchAnalyticsTimerJob = GetSearchAnalyticsTimerJob();
		DateTime dateTime = DateTime.UtcNow - TimeSpan.FromMinutes(1.0);
		bool flag = true;
		try
		{
			while (IsQueryLogJobRunning())
			{
				Thread.Sleep(5000);
			}
			AccessSearchApiWithRetries(SearchApiMode.SetSearchAppState);
			QueryLogSettings.LinksStoreRepartitioningInProgress = true;
			Microsoft.Office.Server.Search.Query.QueryLogProcessor queryLogProcessor = new Microsoft.Office.Server.Search.Query.QueryLogProcessor(ssa);
			queryLogProcessor.ProcessRawQueryLogs();
			ULS.SendTraceTag(1626185u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': Refactoring query logs.", ssa.Name);
			Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection actions = new Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection(SearchApplication, newSearchTopologyId);
			try
			{
				Microsoft.Office.Server.Search.Administration.IRefactoringDispatcher refactoringDispatcher = CreateLinksStoreTasksDispatcher(oldStores, newStores, actions, LinksStoreTaskMode.QueryLog);
				while (!refactoringDispatcher.IsCompleted)
				{
					Thread.Sleep(1000);
					refactoringDispatcher.Update();
				}
				ULS.SendTraceTag(1626186u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': Refactoring search analytics.", ssa.Name);
			}
			finally
			{
				ConfigureQLogNormalIndexes(oldStores, newStores, ssa);
			}
			if (SASettings.LinksStoreRepartitioningInProgress == Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Aborting)
			{
				throw new InvalidOperationException("Could not run Links Stores repartitioning while it is being aborted.");
			}
			if (AccessSearchApiWithRetries(SearchApiMode.IsPausedForLinkRepartitioning))
			{
				ULS.SendTraceTag(2446471u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SSA was already paused for refactoring so continuing where we left off. Currently in stage {0}", SASettings.LinksStoreRepartitioningInProgress);
			}
			else
			{
				flag = searchAnalyticsTimerJob.JobScheduleDisabled;
				if (!flag)
				{
					searchAnalyticsTimerJob.DisableJobSchedule();
				}
				if (searchAnalyticsTimerJob.GetAnalysisInfo().State == AnalysisState.EnginePaused)
				{
					throw new InvalidOperationException("Search Analytics analysis is in state EnginePaused, but SSA is not paused for LinkDBRepartitioning. Make sure SSA is not already paused when moving LinkDBs.");
				}
				try
				{
					searchAnalyticsTimerJob.StopAnalysis();
				}
				catch (Exception innerException)
				{
					throw new InvalidOperationException("Unable to verify that Search Analytics analysis is not running now.", innerException);
				}
				AccessSearchApiWithRetries(SearchApiMode.PauseSSA);
				dateTime = DateTime.UtcNow;
			}
			if (SASettings.LinksStoreRepartitioningInProgress != Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Completing && SASettings.LinksStoreRepartitioningInProgress != Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Completed)
			{
				SearchApplication = (SearchServiceApplication)SearchApplication.Clone();
				Microsoft.Office.Server.Search.Administration.IRefactoringDispatcher refactoringDispatcher2;
				if (SASettings.LinksStoreRepartitioningInProgress != Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Running)
				{
					ULS.SendTraceTag(2429571u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Performing complete refactoring of Links Stores");
					SASettings.LinksStoreRepartitioningInProgress = Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Initializing;
					QueryLogSettings.LinksStoreRepartitioningInProgress = false;
					SASettings.Backup();
					Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection actions2 = new Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection(SearchApplication, newSearchTopologyId);
					refactoringDispatcher2 = CreateLinksStoreTasksDispatcher(oldStores, newStores, actions2, LinksStoreTaskMode.SearchAnalytics);
					SASettings.Refresh();
					if (SASettings.Aborted)
					{
						return;
					}
					SASettings.LinksStoreRepartitioningInProgress = Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Running;
				}
				else
				{
					ULS.SendTraceTag(2429572u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Resuming existing refactoring of Links Stores");
					Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection actions3 = new Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection(SearchApplication, newSearchTopologyId);
					refactoringDispatcher2 = CreateLinksStoreTasksDispatcher(oldStores, newStores, actions3, LinksStoreTaskMode.SearchAnalyticsExistingOnly);
				}
				while (!refactoringDispatcher2.IsCompleted)
				{
					Thread.Sleep(1000);
					refactoringDispatcher2.Update();
				}
				SASettings.Refresh();
				if (SASettings.Aborted)
				{
					return;
				}
				SASettings.LinksStoreRepartitioningInProgress = Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Completing;
			}
			if (SASettings.LinksStoreRepartitioningInProgress == Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Completing)
			{
				ULS.SendTraceTag(2429573u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Finished copying data to all Links Stores");
				int num = 10;
				int num2 = 0;
				while (true)
				{
					num2++;
					SASettings.Refresh();
					if (SASettings.Aborted)
					{
						return;
					}
					try
					{
						ULS.SendTraceTag(2429574u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Renaming tables and recreating indexes in Links Stores, this may take a while..");
						Parallel.ForEach(SearchApplication.LinksStores, delegate(LinksStore store)
						{
							Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.ExecuteCreateIndexesForDynamicTemporaryTables(store.Database.SqlSession);
							CommitTemporarySearchAnalyticsTables(store.Database.SqlSession);
							Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.ExecuteSqlForLinksStoreDynamicTables(store.Database.SqlSession, Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.GetCommitTempTablesSql);
							ULS.SendTraceTag(2429575u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Finished renaming tables and recreating indexes in Links Store {0}", store.Name);
						});
					}
					catch (SqlException ex)
					{
						if (num2 < num)
						{
							ULS.SendTraceTag(2429576u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "SqlException caught while completing Links Store refactoring, attempt {0}. Exception: {1}", num2, ex);
							Thread.Sleep(TimeSpan.FromMinutes(1.0));
							continue;
						}
						throw;
					}
					break;
				}
				SASettings.RemoveBackup();
				ULS.SendTraceTag(2429577u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Cleaning up temporary Search Analytics tables in Links Stores after refactoring..");
				num2 = 0;
				while (true)
				{
					num2++;
					try
					{
						oldStores.Union(newStores, new LinksStoreComparer());
						foreach (LinksStore item in (IEnumerable<LinksStore>)SearchApplication.LinksStores)
						{
							CleanupTemporarySearchAnalyticsTables(item.Database.SqlSession);
							Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.ExecuteSqlForLinksStoreDynamicTables(item.Database.SqlSession, Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.GetCleanupTempTablesSql);
						}
						IEnumerable<LinksStore> enumerable = oldStores.Except(newStores, new LinksStoreComparer());
						foreach (LinksStore item2 in enumerable)
						{
							TruncateSearchAnalyticsTable(item2.Database.SqlSession);
							TruncateSearchAlertsTable(item2.Database.SqlSession);
							Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.ExecuteSqlForLinksStoreDynamicTables(item2.Database.SqlSession, Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.GetTruncateDynamicTablesSql);
						}
					}
					catch (SqlException ex2)
					{
						if (num2 < num)
						{
							ULS.SendTraceTag(2429578u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "SqlException caught while cleaning up after Links Store refactoring, attempt {0}. Exception: {1}", num2, ex2);
							Thread.Sleep(TimeSpan.FromMinutes(1.0));
							continue;
						}
						throw;
					}
					break;
				}
				ULS.SendTraceTag(2429579u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search Analytics Links Store refactoring completed");
				SearchApplication = (SearchServiceApplication)SearchApplication.Clone();
				Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(SearchApplication);
				searchAnalyticsApi.UpdateIncrementalTimestampsAfterRepartitioning();
				SASettings.LinksStoreRepartitioningInProgress = Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Completed;
			}
		}
		finally
		{
			if (!flag)
			{
				searchAnalyticsTimerJob.EnableJobSchedule();
			}
			if (QueryLogSettings.LinksStoreRepartitioningInProgress)
			{
				QueryLogSettings.LinksStoreRepartitioningInProgress = false;
			}
			if (SASettings.LinksStoreRepartitioningInProgress == Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Completed || SASettings.LinksStoreRepartitioningInProgress == Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.None)
			{
				TimeSpan timeSpan = DateTime.UtcNow - dateTime;
				if (timeSpan < TimeSpan.FromMinutes(1.0))
				{
					Thread.Sleep(TimeSpan.FromMinutes(1.0) - timeSpan);
				}
				AccessSearchApiWithRetries(SearchApiMode.ResumeSSA);
				SASettings.LinksStoreRepartitioningInProgress = Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.None;
			}
		}
		ULS.SendTraceTag(1626187u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': done.", ssa.Name);
	}

	private SearchAnalyticsJob GetSearchAnalyticsTimerJob()
	{
		SearchService local = SearchService.Local;
		if (local == null)
		{
			throw new InvalidOperationException("Could not run LinksStores repartitioning: unable to locate SearchService");
		}
		string name = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.Analytics_TimerJobName), new object[1] { SearchApplication.Id });
		AnalyticsJobDefinition value = local.JobDefinitions.GetValue<AnalyticsJobDefinition>(name);
		if (value == null)
		{
			throw new InvalidOperationException("Could not run LinksStores repartitioning: unable to locate SearchService");
		}
		return (SearchAnalyticsJob)value.GetAnalysis(typeof(SearchAnalyticsJob));
	}

	public void CancelRefactorLinksStores(SearchServiceApplication ssa, Guid cancelSearchTopologyId)
	{
		if (ssa == null)
		{
			throw new ArgumentNullException("ssa");
		}
		SearchApplication = ssa;
		ULS.SendTraceTag(1070034u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "LinksStoresRefactoring for SearchApplication '{0}': Cancel refactoring links stores.", ssa.Name);
		Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection actions = new Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection(SearchApplication, cancelSearchTopologyId);
		Microsoft.Office.Server.Search.Administration.IRefactoringDispatcher refactoringDispatcher = CreateCancelLinksStoreTasksDispatcher(cancelSearchTopologyId, actions, isSearchAnalyticsMove: false);
		while (!refactoringDispatcher.IsCompleted)
		{
			Thread.Sleep(1000);
			refactoringDispatcher.Update();
		}
		SASettings = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsSettings(SearchApplication);
		if (SASettings.LinksStoreRepartitioningInProgress == Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.None || SASettings.LinksStoreRepartitioningInProgress == Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Aborted)
		{
			throw new InvalidOperationException("Links Store refactoring of Search Analytics not currently running, not aborting");
		}
		if (SASettings.LinksStoreRepartitioningInProgress == Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Initializing || SASettings.LinksStoreRepartitioningInProgress == Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Running)
		{
			SASettings.LinksStoreRepartitioningInProgress = Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Aborting;
			Thread.Sleep(TimeSpan.FromSeconds(10.0));
			SASettings.Refresh();
			if (SASettings.LinksStoreRepartitioningInProgress != Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Aborting)
			{
				throw new InvalidOperationException("Cannot abort refactoring of Search Analytics while the cmdlet is currently running");
			}
			Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection actions2 = new Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection(SearchApplication, cancelSearchTopologyId);
			Microsoft.Office.Server.Search.Administration.IRefactoringDispatcher refactoringDispatcher2 = CreateCancelLinksStoreTasksDispatcher(cancelSearchTopologyId, actions2, isSearchAnalyticsMove: true);
			ULS.SendTraceTag(2429580u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Links Store refactoring currently executing for Search Analytics, aborting");
			while (!refactoringDispatcher2.IsCompleted)
			{
				Thread.Sleep(1000);
				refactoringDispatcher2.Update();
			}
		}
		ULS.SendTraceTag(2429581u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Rolling back Search Analytics tables in all Links Stores");
		int num = 10;
		int num2 = 0;
		while (true)
		{
			num2++;
			try
			{
				foreach (LinksStore item in (IEnumerable<LinksStore>)SearchApplication.LinksStores)
				{
					RollbackTemporarySearchAnalyticsTables(item.Database.SqlSession);
					Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.ExecuteSqlForLinksStoreDynamicTables(item.Database.SqlSession, Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.GetRollbackTempTablesSql);
				}
				SASettings.RestoreBackup();
			}
			catch (SqlException ex)
			{
				if (num2 < num)
				{
					ULS.SendTraceTag(2429582u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "SqlException caught while rolling back Links Store refactoring, attempt {0}. Exception: {1}", num2, ex);
					Thread.Sleep(TimeSpan.FromMinutes(1.0));
					continue;
				}
				throw;
			}
			break;
		}
		SASettings.LinksStoreRepartitioningInProgress = Microsoft.Office.Server.Search.Analytics.SearchAnalyticsRepartitioningStage.Aborted;
		ULS.SendTraceTag(2429583u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Rollback of Search Analytics tables in all Links Stores succeeded");
		AccessSearchApiWithRetries(SearchApiMode.ResumeSSA);
	}

	private bool AccessSearchApiWithRetries(SearchApiMode mode)
	{
		TimeSpan timeSpan = TimeSpan.FromMinutes(15.0);
		int num = 0;
		DateTime utcNow = DateTime.UtcNow;
		while (true)
		{
			num++;
			bool flag = false;
			try
			{
				switch (mode)
				{
				case SearchApiMode.SetSearchAppState:
					if (SearchApplication.BackupIsRunning || SearchApplication.RestoreIsRunning)
					{
						flag = true;
						throw new InvalidOperationException("Could not run Links Stores repartitioning when system is performing backup or restore.");
					}
					if ((SearchApplication.ApplicationState & 0x40) == 0)
					{
						SearchApplication.SetApplicationState(Microsoft.Office.Server.Search.Administration.SearchApplicationState.MoveLinkPartitions);
					}
					goto end_IL_0017;
				case SearchApiMode.IsPausedForLinkRepartitioning:
					return SearchApplication.SearchApi.IsSystemPausedForRefactoring(64);
				case SearchApiMode.PauseSSA:
					if (SearchApplication.Pause(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPS_PAUSE_FOR_LINK_REFACTORING))
					{
						ULS.SendTraceTag(2230473u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Successfully paused for refactoring Links Stores");
						goto end_IL_0017;
					}
					throw new InvalidOperationException("Failed to pause SSA.");
				case SearchApiMode.ResumeSSA:
					SearchApplication.ResetApplicationState(Microsoft.Office.Server.Search.Administration.SearchApplicationState.MoveLinkPartitions);
					if (SearchApplication.Resume(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPS_PAUSE_FOR_LINK_REFACTORING))
					{
						ULS.SendTraceTag(2446472u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Successfully resumed after refactoring Links Stores");
						goto end_IL_0017;
					}
					throw new InvalidOperationException("Failed to resume SSA");
				}
			}
			catch (Exception ex)
			{
				if (flag)
				{
					throw;
				}
				string text = mode switch
				{
					SearchApiMode.SetSearchAppState => "check for backup or restore in progress", 
					SearchApiMode.ResumeSSA => "resume SSA", 
					_ => "pause SSA", 
				};
				ULS.SendTraceTag(2409678u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "LinksStoresRefactoring failed to {0}: {1}", text, ex);
				bool flag2 = utcNow + timeSpan < DateTime.UtcNow;
				if (num >= 16 || flag2)
				{
					ULS.SendTraceTag(2409679u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "LinksStoresRefactoring giving up attempt to {0}. Please fix problem and run refactoring again", text);
					throw;
				}
				ULS.SendTraceTag(2409680u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring will wait {0} seconds and reattempt to {1}", 60, text);
				Thread.Sleep(TimeSpan.FromSeconds(60.0));
				try
				{
					SearchApplication.Update();
				}
				catch (SPUpdatedConcurrencyException)
				{
					SearchApplication = SearchApplication.Clone() as SearchServiceApplication;
				}
			}
			continue;
			end_IL_0017:
			break;
		}
		return true;
	}

	private Microsoft.Office.Server.Search.Administration.IRefactoringDispatcher CreateCancelLinksStoreTasksDispatcher(Guid cancelSearchTopologyId, Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection actions, bool isSearchAnalyticsMove)
	{
		Microsoft.Office.Server.Search.Administration.TopologyActivationAction topologyActivationAction;
		bool flag;
		Microsoft.Office.Server.Search.Administration.TopologyActivationAction value;
		if (isSearchAnalyticsMove)
		{
			topologyActivationAction = actions.EnsureAction("LinksStoreSearchAnalyticsCleanup");
			flag = actions.TryGetValue("LinksStoreSearchAnalyticsRefactoring", out value);
		}
		else
		{
			topologyActivationAction = actions.EnsureAction("LinksStoreQLogCleanup");
			flag = actions.TryGetValue("LinksStoreQLogRefactoring", out value);
		}
		if (flag && !isSearchAnalyticsMove)
		{
			if (isSearchAnalyticsMove)
			{
				topologyActivationAction.RefactoringTasks.ForceRefresh();
			}
			else
			{
				List<LinksStoreMoveTaskInfo> list = new List<LinksStoreMoveTaskInfo>();
				foreach (Microsoft.Office.Server.Search.Administration.RefactoringTask item2 in (IEnumerable<Microsoft.Office.Server.Search.Administration.RefactoringTask>)value.RefactoringTasks)
				{
					if (item2.State != Microsoft.Office.Server.Search.Administration.RefactoringTaskState.NotStarted && item2.State != Microsoft.Office.Server.Search.Administration.RefactoringTaskState.Completed)
					{
						Microsoft.Office.Server.Search.Administration.LinksStoreTaskScheduler.GetInvertedTask(item2, out var _, out var sourceComponentId, out var destinationComponentId);
						LinksStoreMoveTaskInfo item = new LinksStoreMoveTaskInfo(sourceComponentId, destinationComponentId, item2.Parts[0]);
						list.Add(item);
					}
				}
				EnsureLinksStoreQueryLogTasksSet(topologyActivationAction, list);
			}
		}
		topologyActivationAction.Start();
		List<string> list2 = new List<string>();
		list2.Add(SearchApplication.AdminComponent.ServerName);
		return new Microsoft.Office.Server.Search.Administration.LinksStoresRefactoringDispatcher(SearchApplication, topologyActivationAction, list2);
	}

	private Microsoft.Office.Server.Search.Administration.IRefactoringDispatcher CreateLinksStoreTasksDispatcher(LinksStore[] oldStores, LinksStore[] newStores, Microsoft.Office.Server.Search.Administration.TopologyActivationActionCollection actions, LinksStoreTaskMode mode)
	{
		Microsoft.Office.Server.Search.Administration.TopologyActivationAction topologyActivationAction;
		if (mode == LinksStoreTaskMode.QueryLog)
		{
			topologyActivationAction = actions.EnsureAction("LinksStoreQLogRefactoring");
			List<LinksStoreMoveTaskInfo> linksStoreMoveTasks = GetLinksStoreMoveTasks(oldStores, newStores, mode);
			if (linksStoreMoveTasks.Count > 0)
			{
				ConfigureQLogRepartitioningIndexes(oldStores, newStores, SearchApplication);
			}
			EnsureLinksStoreQueryLogTasksSet(topologyActivationAction, linksStoreMoveTasks);
		}
		else
		{
			topologyActivationAction = actions.EnsureAction("LinksStoreSearchAnalyticsRefactoring");
			List<LinksStoreMoveTaskInfo> linksStoreMoveTasks2 = GetLinksStoreMoveTasks(oldStores, newStores, mode);
			EnsureLinksStoreSearchAnalyticsTasksSet(topologyActivationAction, mode, linksStoreMoveTasks2, oldStores, newStores);
		}
		topologyActivationAction.Start();
		List<string> list = new List<string>();
		int num = 1;
		while (SearchApplication.AdminComponent.ServerName == null)
		{
			if (num > 5)
			{
				throw new InvalidOperationException("Could not find ServerName for AdminComponent.");
			}
			ULS.SendTraceTag(2446473u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Could not find name of AdminComponent, attempt {0}. Retrying.", num);
			Thread.Sleep(TimeSpan.FromSeconds(10.0));
			num++;
			SearchApplication = (SearchServiceApplication)SearchApplication.Clone();
		}
		list.Add(SearchApplication.AdminComponent.ServerName);
		return new Microsoft.Office.Server.Search.Administration.LinksStoresRefactoringDispatcher(SearchApplication, topologyActivationAction, list);
	}

	private void ConfigureQLogRepartitioningIndexes(LinksStore[] oldStores, LinksStore[] newStores, SearchServiceApplication ssa)
	{
		ULS.SendTraceTag(2466451u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': Configuring repartitioning query logging indexes.", ssa.Name);
		IEnumerable<LinksStore> source = oldStores.Union(newStores, new LinksStoreComparer());
		Parallel.ForEach(source, delegate(LinksStore db)
		{
			ULS.SendTraceTag(2466452u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': Configuring repartitioning indexes for db {1}.", ssa.Name, db.Id);
			SqlSession sqlSession = db.Database.SqlSession;
			using (SqlCommand sqlCommand = new SqlCommand("proc_MSS_ConfigureQLogRepartitioningIndexes"))
			{
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlSession.ExecuteNonQuery(sqlCommand);
			}
			ULS.SendTraceTag(2466453u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': Completed configuring repartitioning indexes for db {1}.", ssa.Name, db.Id);
		});
		ULS.SendTraceTag(2466454u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': Completed configuring repartitioning query logging indexes.", ssa.Name);
	}

	private void ConfigureQLogNormalIndexes(LinksStore[] oldStores, LinksStore[] newStores, SearchServiceApplication ssa)
	{
		ULS.SendTraceTag(2466455u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': Configuring normal query logging indexes.", ssa.Name);
		IEnumerable<LinksStore> source = oldStores.Union(newStores, new LinksStoreComparer());
		Parallel.ForEach(source, delegate(LinksStore db)
		{
			ULS.SendTraceTag(2466456u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': Configuring normal indexes for db {1}.", ssa.Name, db.Id);
			SqlSession sqlSession = db.Database.SqlSession;
			using (SqlCommand sqlCommand = new SqlCommand("proc_MSS_ConfigureQLogNormalIndexes"))
			{
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlSession.ExecuteNonQuery(sqlCommand);
			}
			ULS.SendTraceTag(2466457u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': Completed configuring normal indexes for db {1}.", ssa.Name, db.Id);
		});
		ULS.SendTraceTag(2466458u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "LinksStoresRefactoring for SearchApplication '{0}': Completed configuring normal query logging indexes.", ssa.Name);
	}

	private List<LinksStoreMoveTaskInfo> GetLinksStoreMoveTasks(LinksStore[] oldStores, LinksStore[] newStores, LinksStoreTaskMode mode)
	{
		List<LinksStoreMoveTaskInfo> list = new List<LinksStoreMoveTaskInfo>();
		int num = 0;
		int num2 = ((mode == LinksStoreTaskMode.QueryLog) ? 4096 : 4096);
		int[] array = new int[num2];
		Array.Clear(array, 0, num2);
		Dictionary<Guid, int> dictionary = new Dictionary<Guid, int>();
		StatisticsMethod statisticsMethod = ((mode == LinksStoreTaskMode.QueryLog) ? new StatisticsMethod(GetPageImpressionStat) : new StatisticsMethod(GetSearchAnalyticsStat));
		foreach (LinksStore linksStore in oldStores)
		{
			int num3 = statisticsMethod(array, linksStore.Database.SqlSession);
			dictionary[linksStore.Id] = num3;
			num += num3;
			ULS.SendTraceTag(1626188u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "GetLinksStoreMoveTasks({0}): Store {1}, items count {2}.", GetMoveType(mode), linksStore.Id, num3);
		}
		ULS.SendTraceTag(1626189u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "GetLinksStoreMoveTasks({0}): Total bucket items {1}.", GetMoveType(mode), num);
		List<int> list2 = new List<int>();
		HashSet<Guid> hashSet = new HashSet<Guid>();
		foreach (LinksStore linksStore2 in newStores)
		{
			if (dictionary.ContainsKey(linksStore2.Id))
			{
				list2.Add(dictionary[linksStore2.Id]);
				hashSet.Add(linksStore2.Id);
			}
			else
			{
				list2.Add(0);
			}
			ULS.SendTraceTag(2466459u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "GetLinksStoreMoveTasks({0}): Store {1} item count {2}.", GetMoveType(mode), linksStore2.Id, list2[list2.Count - 1]);
		}
		int num4 = newStores.Length;
		int num5 = num / num4 + 1;
		ULS.SendTraceTag(1626190u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "GetLinksStoreMoveTasks({0}): Average items per store {1}.", GetMoveType(mode), num5);
		ULS.SendTraceTag(1848718u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "GetLinksStoreMoveTasks({0}): Rebalance deleted stores.", GetMoveType(mode));
		foreach (LinksStore linksStore3 in oldStores)
		{
			if (hashSet.Contains(linksStore3.Id))
			{
				continue;
			}
			ULS.SendTraceTag(1626191u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "GetLinksStoreMoveTasks({0}): Store {1} is removed.", GetMoveType(mode), linksStore3.Id);
			List<BucketInfo> storeBuckets = GetStoreBuckets(linksStore3.Id, array, mode);
			foreach (BucketInfo item in storeBuckets)
			{
				AssignBucketToMinStore(linksStore3.Id, item, newStores, list2, list, mode);
			}
		}
		ULS.SendTraceTag(1848719u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "GetLinksStoreMoveTasks({0}): Rebalance existing stores.", GetMoveType(mode));
		int num6 = 0;
		List<int> list3 = new List<int>();
		List<List<BucketInfo>> list4 = new List<List<BucketInfo>>();
		int num7 = 0;
		foreach (LinksStore linksStore4 in newStores)
		{
			List<BucketInfo> storeBuckets2 = GetStoreBuckets(linksStore4.Id, array, mode);
			list4.Add(storeBuckets2);
			int num8 = storeBuckets2.FindIndex((BucketInfo info) => info.stat == 0);
			if (num8 >= 0)
			{
				int num9 = storeBuckets2.Count - num8;
				list3.Add(num9);
				num6 += num9;
			}
			else
			{
				list3.Add(0);
			}
			if (list2[num7] > num5)
			{
				foreach (BucketInfo item2 in storeBuckets2)
				{
					if (item2.stat > 0 && list2[num7] - item2.stat >= num5)
					{
						AssignBucketToMinStore(linksStore4.Id, item2, newStores, list2, list, mode);
						list2[num7] -= item2.stat;
					}
				}
			}
			num7++;
		}
		ULS.SendTraceTag(1848720u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "GetLinksStoreMoveTasks({0}): Rebalance empty buckets.", GetMoveType(mode));
		int num10 = num6 / num4 + 1;
		num7 = 0;
		for (int num11 = 0; num11 < newStores.Length; num11++)
		{
			_ = newStores[num11];
			if (list3[num7] > num10)
			{
				List<BucketInfo> list5 = list4[num7];
				int num12 = list5.FindIndex((BucketInfo info) => info.stat == 0);
				if (num12 >= 0)
				{
					while (list3[num7] > num10)
					{
						AssignEmptyBucket(list5[num12], newStores, list3, mode);
						list3[num7]--;
						num12++;
					}
				}
			}
			num7++;
		}
		HashSet<int> hashSet2 = new HashSet<int>();
		foreach (LinksStoreMoveTaskInfo item3 in list)
		{
			if (hashSet2.Contains(item3.bucketId))
			{
				ULS.SendTraceTag(1070035u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "GetLinksStoreMoveTasks: partitioning error: {0} bucket {1} moved twice.", GetMoveType(mode), item3.bucketId);
				throw new InvalidOperationException();
			}
			hashSet2.Add(item3.bucketId);
		}
		foreach (LinksStoreMoveTaskInfo item4 in list)
		{
			if (item4.fromLinksStoreId == item4.toLinksStoreId)
			{
				ULS.SendTraceTag(1070036u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "GetLinksStoreMoveTasks: {0} bucket {1} moved within the same store {2}.", GetMoveType(mode), item4.bucketId, item4.fromLinksStoreId);
				throw new InvalidOperationException();
			}
			hashSet2.Add(item4.bucketId);
		}
		ULS.SendTraceTag(1848721u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "GetLinksStoreMoveTasks({0}): created {1} move tasks.", GetMoveType(mode), list.Count);
		return list;
	}

	private static string GetMoveType(LinksStoreTaskMode mode)
	{
		if (mode == LinksStoreTaskMode.QueryLog)
		{
			return "query log";
		}
		return "search analytics";
	}

	private void AssignEmptyBucket(BucketInfo bucketInfo, LinksStore[] newStores, List<int> newStoreEmptyBucketStat, LinksStoreTaskMode mode)
	{
		int index = 0;
		Guid guid = Guid.Empty;
		int num = int.MaxValue;
		int num2 = 0;
		foreach (LinksStore linksStore in newStores)
		{
			if (newStoreEmptyBucketStat[num2] < num)
			{
				num = newStoreEmptyBucketStat[num2];
				index = num2;
				guid = linksStore.Id;
			}
			num2++;
		}
		newStoreEmptyBucketStat[index]++;
		if (mode == LinksStoreTaskMode.QueryLog)
		{
			QueryLogSettings.UpdatePartition((short)bucketInfo.bucketId, guid);
		}
		else
		{
			SASettings.UpdatePartition((short)bucketInfo.bucketId, guid);
		}
		ULS.SendTraceTag(1070037u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "AssignEmptyBucket: {0} bucket {1} is reassigned to store {2}.", GetMoveType(mode), bucketInfo.bucketId, guid);
	}

	private void AssignBucketToMinStore(Guid oldStoreId, BucketInfo bucketInfo, LinksStore[] newStores, List<int> newStoreStat, List<LinksStoreMoveTaskInfo> moveTasks, LinksStoreTaskMode mode)
	{
		if (bucketInfo.stat == 0)
		{
			Guid id = newStores[0].Id;
			if (mode == LinksStoreTaskMode.QueryLog)
			{
				QueryLogSettings.UpdatePartition((short)bucketInfo.bucketId, id);
			}
			else
			{
				SASettings.UpdatePartition((short)bucketInfo.bucketId, id);
			}
			ULS.SendTraceTag(1848722u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "AssignBucketToMinStore: {0} empty bucket {1} is reassigned to store {2}.", GetMoveType(mode), bucketInfo.bucketId, id);
			return;
		}
		int index = 0;
		Guid guid = Guid.Empty;
		int num = int.MaxValue;
		int num2 = 0;
		foreach (LinksStore linksStore in newStores)
		{
			if (newStoreStat[num2] < num)
			{
				num = newStoreStat[num2];
				index = num2;
				guid = linksStore.Id;
			}
			num2++;
		}
		LinksStoreMoveTaskInfo linksStoreMoveTaskInfo = new LinksStoreMoveTaskInfo(oldStoreId, guid, bucketInfo.bucketId);
		moveTasks.Add(linksStoreMoveTaskInfo);
		newStoreStat[index] += bucketInfo.stat;
		ULS.SendTraceTag(1070038u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "AssignBucketToMinStore: {0} bucket {1} with {2} items is reassigned to store {3}. New store items count {4}.", GetMoveType(mode), linksStoreMoveTaskInfo.bucketId, bucketInfo.stat, guid, newStoreStat[index]);
	}

	private List<BucketInfo> GetStoreBuckets(Guid storeId, int[] bucketStat, LinksStoreTaskMode mode)
	{
		List<BucketInfo> list = new List<BucketInfo>();
		SqlSession sqlSession = SearchApplication.SearchAdminDatabase.SqlSession;
		string cmdText = ((mode == LinksStoreTaskMode.QueryLog) ? "proc_MSS_QLog_GetLinksStoreBuckets" : "proc_MSS_SearchAnalytics_GetLinksStoreBuckets");
		using (SqlCommand sqlCommand = new SqlCommand(cmdText))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@linksStoreId", SqlDbType.UniqueIdentifier).Value = storeId;
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				int num = (int)sqlDataReader[0];
				BucketInfo bucketInfo = new BucketInfo();
				bucketInfo.bucketId = num;
				bucketInfo.stat = bucketStat[num];
				list.Add(bucketInfo);
			}
		}
		BucketInfoComparer comparer = new BucketInfoComparer();
		list.Sort(comparer);
		return list;
	}

	private static int GetPageImpressionStat(int[] bucketStat, SqlSession lnkStore)
	{
		int num = 0;
		using SqlCommand sqlCommand = new SqlCommand("proc_MSS_QLog_GetPageImpressionBucketStat");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		using SqlDataReader sqlDataReader = lnkStore.ExecuteReader(sqlCommand);
		while (sqlDataReader.Read())
		{
			int num2 = (int)sqlDataReader[0];
			num += (bucketStat[num2] = (int)sqlDataReader[1]);
		}
		return num;
	}

	private static int GetSearchAnalyticsStat(int[] bucketStat, SqlSession lnkStore)
	{
		int num = 0;
		using SqlCommand sqlCommand = new SqlCommand("proc_MSS_GetSearchAnalyticsBucketStat");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		using SqlDataReader sqlDataReader = lnkStore.ExecuteReader(sqlCommand);
		while (sqlDataReader.Read())
		{
			short num2 = (short)sqlDataReader[0];
			num += (bucketStat[num2] = (int)sqlDataReader[1]);
		}
		return num;
	}

	private static void CreateTemporarySearchAnalyticsTables(SqlSession lnkStore)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_RefactoringCreateTempTables");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		lnkStore.ExecuteNonQuery(sqlCommand);
	}

	private static void CommitTemporarySearchAnalyticsTables(SqlSession lnkStore)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_RefactoringCommitTempTables");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		lnkStore.ExecuteNonQuery(sqlCommand);
	}

	private static void CleanupTemporarySearchAnalyticsTables(SqlSession lnkStore)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_RefactoringCleanupBackupTables");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		lnkStore.ExecuteNonQuery(sqlCommand);
	}

	private static void RollbackTemporarySearchAnalyticsTables(SqlSession lnkStore)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_RefactoringRollbackTempTables");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		lnkStore.ExecuteNonQuery(sqlCommand);
	}

	private static void TruncateSearchAnalyticsTable(SqlSession lnkStore)
	{
		using SqlCommand sqlCommand = new SqlCommand("TRUNCATE TABLE dbo.MSSSearchAnalytics");
		sqlCommand.CommandType = CommandType.Text;
		lnkStore.ExecuteNonQuery(sqlCommand);
	}

	private static void TruncateSearchAlertsTable(SqlSession lnkStore)
	{
		using SqlCommand sqlCommand = new SqlCommand("TRUNCATE TABLE dbo.MSSSearchAlertsDocumentInfo");
		sqlCommand.CommandType = CommandType.Text;
		lnkStore.ExecuteNonQuery(sqlCommand);
	}

	private void EnsureLinksStoreQueryLogTasksSet(Microsoft.Office.Server.Search.Administration.TopologyActivationAction linksStoreAction, List<LinksStoreMoveTaskInfo> tasks)
	{
		Dictionary<LinksStoreMoveDirection, int> dictionary = new Dictionary<LinksStoreMoveDirection, int>();
		foreach (Microsoft.Office.Server.Search.Administration.RefactoringTask item in (IEnumerable<Microsoft.Office.Server.Search.Administration.RefactoringTask>)linksStoreAction.RefactoringTasks)
		{
			dictionary[new LinksStoreMoveDirection(item.SourceComponentId, item.DestinationComponentId)] = item.Id;
		}
		foreach (LinksStoreMoveTaskInfo task in tasks)
		{
			if (!dictionary.ContainsKey(new LinksStoreMoveDirection(task.fromLinksStoreId, task.toLinksStoreId)))
			{
				ULS.SendTraceTag(1070043u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EnsureLinksStoreTasksSet: creating new links store move task: {0} bucket {1}, from {2}, to {3}.", GetMoveType(LinksStoreTaskMode.QueryLog), task.bucketId, task.fromLinksStoreId, task.toLinksStoreId);
				List<int> list = new List<int>();
				list.Add(task.bucketId);
				linksStoreAction.RefactoringTasks.Create(Microsoft.Office.Server.Search.Administration.RefactoringTaskType.LinksStoreMove, task.fromLinksStoreId, task.toLinksStoreId, 0L, 1L, list);
			}
		}
	}

	private void EnsureLinksStoreSearchAnalyticsTasksSet(Microsoft.Office.Server.Search.Administration.TopologyActivationAction linksStoreAction, LinksStoreTaskMode mode, List<LinksStoreMoveTaskInfo> tasks, LinksStore[] oldStores, LinksStore[] newStores)
	{
		Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.DiscoverLinksStoreMoveTaskTypes(oldStores);
		Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.EnsureTablesExistForTaskTypes(oldStores, Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.MoveTaskTypes);
		if (mode == LinksStoreTaskMode.SearchAnalyticsExistingOnly)
		{
			ULS.SendTraceTag(2429584u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "CreateLinksStoreTasksDispatcher: Search analytics refactoring already running, not re-creating temp tables");
		}
		else
		{
			foreach (LinksStoreMoveTaskInfo task in tasks)
			{
				SASettings.UpdatePartition((short)task.bucketId, task.toLinksStoreId);
			}
			foreach (LinksStore item in (IEnumerable<LinksStore>)SearchApplication.LinksStores)
			{
				CreateTemporarySearchAnalyticsTables(item.Database.SqlSession);
				Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.ExecuteSqlForLinksStoreDynamicTables(item.Database.SqlSession, Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.GetCreateTempTablesSql);
			}
		}
		linksStoreAction.RefactoringTasks.EnsureRefresh();
		if (mode != LinksStoreTaskMode.SearchAnalyticsExistingOnly && linksStoreAction.Finished)
		{
			throw new InvalidOperationException("Could not run Links Stores repartitioning with an already completed RepartitioningID");
		}
		if (mode == LinksStoreTaskMode.SearchAnalyticsExistingOnly && linksStoreAction.RefactoringTasks.Count > 0)
		{
			ULS.SendTraceTag(2429585u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EnsureLinksStoreTasksSet: {0} existing tasks found, not creating new tasks", linksStoreAction.RefactoringTasks.Count);
			return;
		}
		Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.EnsureTablesExistForTaskTypes(newStores, Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.MoveTaskTypes);
		IEnumerable<LinksStore> enumerable = oldStores.Union(newStores, new LinksStoreComparer());
		foreach (LinksStore item2 in enumerable)
		{
			ULS.SendTraceTag(2429586u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EnsureLinksStoreTasksSet: creating new links store move task: {0} from {1}.", GetMoveType(LinksStoreTaskMode.SearchAnalytics), item2.Id);
			foreach (Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType moveTaskType in Microsoft.Office.Server.Search.Administration.LinksStoreRefactoringUtil.MoveTaskTypes)
			{
				long rowIdFirst = 0L;
				long rowIdLast = 0L;
				if (!Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi.GetLinksDbRowIdRangeForTaskType(item2.Database.SqlSession, moveTaskType, ref rowIdFirst, ref rowIdLast))
				{
					ULS.SendTraceTag(2429587u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EnsureLinksStoreTasksSet: {0} DB {1} is empty, skipping", moveTaskType.ToString(), item2.Name);
					continue;
				}
				ULS.SendTraceTag(2429588u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EnsureLinksStoreTasksSet: {0} DB {1} has rows {2} to {3}", moveTaskType.ToString(), item2.Name, rowIdFirst, rowIdLast);
				long num = 1000000L;
				while (rowIdFirst <= rowIdLast)
				{
					long num2 = Math.Min(rowIdFirst + num - 1, rowIdLast);
					ULS.SendTraceTag(2429589u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EnsureLinksStoreTasksSet: batching {0} DB {1} rows {2} to {3}", moveTaskType.ToString(), item2.Name, rowIdFirst, num2);
					List<int> list = new List<int>();
					list.Add((int)moveTaskType);
					List<int> parts = list;
					linksStoreAction.RefactoringTasks.Create(Microsoft.Office.Server.Search.Administration.RefactoringTaskType.LinksStoreSearchAnalyticsMove, item2.Id, item2.Id, rowIdFirst, num2, parts);
					rowIdFirst = num2 + 1;
				}
			}
		}
		linksStoreAction.RefactoringTasks.ForceRefresh();
	}
}
