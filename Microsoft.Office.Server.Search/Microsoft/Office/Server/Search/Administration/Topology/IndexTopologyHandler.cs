using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.ServiceModel;
using System.Threading;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Ceres.Common.Utils.Collections;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.CoreServices.Tools.Management.SystemController;
using Microsoft.Ceres.Flighting;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Ceres.SearchCore.Admin.Clustering;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.Admin.Model;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Ceres.SearchCore.Utils.Topology;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.Office.Server.Search.TenantMapping;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class IndexTopologyHandler : Microsoft.Office.Server.Search.Administration.Topology.CeresTopologyHandler
{
	private class ActivationInfoFactory : Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyActivationInfoFactory
	{
		private readonly Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager;

		public ActivationInfoFactory(Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager)
		{
			this.manager = manager;
		}

		public ISearchTopologyActivationInfo Create()
		{
			return Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo.GetInstance(manager.SearchApplication);
		}
	}

	private class IndexTopologyHandlerMutex
	{
	}

	private class ClusterAgentWrapper : IIndexClusterManagementAgent
	{
		private readonly Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology;

		private readonly Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager;

		private readonly TimeSpan defaultRetryTimeout = TimeSpan.FromSeconds(3.0);

		private readonly TimeSpan defaultConstSleepTime = TimeSpan.FromMilliseconds(100.0);

		private readonly TimeSpan defaultMaxSleepTime = TimeSpan.FromMilliseconds(1000.0);

		public IEnumerable<string> Clusters => RetryWhileNoEndPoint((IIndexClusterManagementAgent agent) => agent.Clusters);

		public ClusterAgentWrapper(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology, Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager)
		{
			this.topology = topology;
			this.manager = manager;
		}

		private T RetryWhileNoEndPoint<T>(Func<IIndexClusterManagementAgent, T> action)
		{
			Exception ex = null;
			DateTime utcNow = DateTime.UtcNow;
			TimeSpan timeSpan = defaultConstSleepTime;
			int num = 1;
			while (DateTime.UtcNow - utcNow < defaultRetryTimeout)
			{
				try
				{
					IEnumerable<IndexComponent> source = topology.Components.OfType<IndexComponent>();
					string adminAgentName = source.First().AdminAgentName;
					IIndexClusterManagementAgent indexClusterManagementAgent = manager.GetIndexClusterManagementAgent(adminAgentName);
					return action(indexClusterManagementAgent);
				}
				catch (ControllerException ex2)
				{
					ex = ex2;
				}
				catch (EndpointNotFoundException ex3)
				{
					ex = ex3;
				}
				catch (ServerTooBusyException ex4)
				{
					ex = ex4;
				}
				catch (InvalidOperationException ex5)
				{
					ex = ex5;
				}
				catch (TimeoutException ex6)
				{
					ex = ex6;
				}
				catch (FaultException exception)
				{
					throw exception.PreserveStackTrace();
				}
				catch (CommunicationException ex7)
				{
					ex = ex7;
				}
				timeSpan += defaultConstSleepTime;
				if (timeSpan > defaultMaxSleepTime)
				{
					timeSpan = defaultMaxSleepTime;
				}
				ULS.SendTraceTag(2115795u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Connection problems with index controller. Sleeping {0} ms before next retry.", new object[1] { timeSpan }));
				ULS.SendTraceTag(2115796u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Exception from WCF connection/call: {0}.", new object[1] { ex.Message }));
				Thread.Sleep(timeSpan);
				num++;
			}
			throw ex.PreserveStackTrace();
		}

		public bool ClusterIsReadyForFeed(string cluster)
		{
			return RetryWhileNoEndPoint((IIndexClusterManagementAgent agent) => agent.ClusterIsReadyForFeed(cluster));
		}

		public IEnumerable<IndexClusterMemberInfo> Members(string cluster)
		{
			return RetryWhileNoEndPoint((IIndexClusterManagementAgent agent) => agent.Members(cluster));
		}

		public string Primary(string cluster)
		{
			return RetryWhileNoEndPoint((IIndexClusterManagementAgent agent) => agent.Primary(cluster));
		}
	}

	private static readonly TimeSpan MinWaitIntervalAgentOperations = TimeSpan.FromMilliseconds(50.0);

	private static readonly TimeSpan MaxWaitIntervalAgentOperations = TimeSpan.FromSeconds(5.0);

	private static StaticState tenantPartitioningState;

	private readonly IndexTopologyHandlerMutex mutex = new IndexTopologyHandlerMutex();

	private readonly ITopologyConfiguration config;

	private readonly Microsoft.Office.Server.Search.Administration.Topology.IIndexSystemModelFactory indexSystemModelFactory;

	private readonly Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyActivationInfoFactory activationInfoFactory;

	private readonly IIndexSystemRepository indexSystemRepository;

	private readonly ITenantDatabaseRepository tenantDatabase;

	private readonly Microsoft.Office.Server.Search.Administration.Topology.ISearchSchemaDatabase searchSchemaDatabase;

	private readonly bool rethrowExceptions;

	internal Microsoft.Office.Server.Search.Administration.Topology.IRepartitionInfo RepartitionInfoOverride { private get; set; }

	internal long? LastIndexConfigChangeTimeOverride { private get; set; }

	internal DateTime? LastSchemaChangeTimeOverride { private get; set; }

	private Microsoft.Office.Server.Search.Administration.Topology.IRepartitionInfo RepartitionInfo => RepartitionInfoOverride ?? Microsoft.Office.Server.Search.Administration.Topology.RepartitionInfo.GetInstance(Manager.SearchApplication);

	private long LastIndexConfigChangeTime
	{
		get
		{
			if (LastIndexConfigChangeTimeOverride.HasValue)
			{
				return LastIndexConfigChangeTimeOverride.Value;
			}
			return new Schema(Manager.SearchApplication).LastForceIndexConfigUpdateTime.Ticks;
		}
	}

	private DateTime LastSchemaChangeTime
	{
		get
		{
			if (LastSchemaChangeTimeOverride.HasValue)
			{
				return LastSchemaChangeTimeOverride.Value;
			}
			return new Schema(Manager.SearchApplication).LastChangeTime;
		}
	}

	public IndexTopologyHandler(Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager, ITopologyConfiguration config)
		: this(manager, config, new Microsoft.Office.Server.Search.Administration.Topology.IndexSystemModelFactoryWrapper(manager.SearchApplication), new ActivationInfoFactory(manager), null, new CachingIndexSystemRepository(new Microsoft.Office.Server.Search.Administration.Topology.IndexSystemRepository(manager.SqlSession, config), new SystemClock(), config.TenantPartitioningClientCacheTTL), new Microsoft.Office.Server.Search.Administration.Topology.SearchSchemaDatabase(manager.SqlSession), rethrowExceptions: false)
	{
		Microsoft.Office.Server.Search.Administration.FailoverSqlSession session = new Microsoft.Office.Server.Search.Administration.FailoverSqlSession(Manager.SqlSession.ConnectionString);
		tenantDatabase = new Microsoft.Office.Server.Search.Administration.Topology.TenantDatabaseRepository(session, indexSystemRepository, config);
	}

	internal IndexTopologyHandler(Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager, ITopologyConfiguration config, Microsoft.Office.Server.Search.Administration.Topology.IIndexSystemModelFactory indexSystemModelFactory, Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyActivationInfoFactory activationInfoFactory, ITenantDatabaseRepository tenantDatabase, IIndexSystemRepository indexSystemRepository, Microsoft.Office.Server.Search.Administration.Topology.ISearchSchemaDatabase searchSchemaDatabase, bool rethrowExceptions)
		: base(manager, typeof(IndexComponent))
	{
		this.config = config;
		this.indexSystemModelFactory = indexSystemModelFactory;
		this.rethrowExceptions = rethrowExceptions;
		this.activationInfoFactory = activationInfoFactory;
		this.indexSystemRepository = indexSystemRepository;
		this.tenantDatabase = tenantDatabase;
		this.searchSchemaDatabase = searchSchemaDatabase;
	}

	protected virtual void Sleep(TimeSpan time)
	{
		Thread.Sleep(time);
	}

	public override void Validate(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology)
	{
		base.Validate(previousTopology, newTopology);
		if (previousTopology != null && previousTopology.ComponentCount > 0)
		{
			lock (mutex)
			{
				new Microsoft.Office.Server.Search.Administration.Topology.IndexTopologyValidator(previousTopology, newTopology, GetIndexControllerManagementAgent(newTopology)).Validate();
			}
		}
	}

	public override void ReadyComponents(IEnumerable<Component> components)
	{
		base.ReadyComponents(components);
		ULS.SendTraceTag(1677510u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Ready components with {0} components.", components.Count());
	}

	private IList<SearchIndexSystemInfo> GenerateDefaults(ISearchTopology topology)
	{
		if (topology == null || topology.ComponentCount == 0)
		{
			return new List<SearchIndexSystemInfo>();
		}
		return new IndexSystemGenerator(Manager.SearchApplicationAccessor.ApplicationName, Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetPartitions(topology), config).Generate().ToList();
	}

	private List<SearchIndexSystemInfo> GenerateIndexSystems(ISearchTopology topology)
	{
		List<SearchIndexSystemInfo> list = indexSystemRepository.GetAll().ToList();
		if (!list.Any())
		{
			list = GenerateDefaults(topology).ToList();
			foreach (SearchIndexSystemInfo item in list)
			{
				indexSystemRepository.Add(item);
			}
		}
		return list;
	}

	public override void RedistributeData(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology)
	{
		ULS.SendTraceTag(2495323u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Starting to execute Index RedistributeData method.");
		lock (mutex)
		{
			Lazy<IndexSystemSchema> schema = new Lazy<IndexSystemSchema>(indexSystemModelFactory.CreateSchema);
			UpdateSchemaConfiguration(schema);
			List<SearchIndexSystemInfo> list = GenerateIndexSystems(previousTopology);
			IIndexClusterManagementAgent indexClusterManagementAgent = GetIndexClusterManagementAgent(newTopology);
			IIndexControllerManagementAgent indexControllerManagementAgent = GetIndexControllerManagementAgent(newTopology);
			IndexSystemMerger indexSystemMerger = new IndexSystemMerger(new IndexSystemChecker(indexClusterManagementAgent, indexControllerManagementAgent), IndexSystemGenerator.DefaultIndexSystemName(Manager.SearchApplicationAccessor.ApplicationName, IndexSystemIndexType.FastServer), !VariantConfiguration.IsFeatureEnabled(ExpFeatureId.TenantPartitioningForceOpenIndexSystems));
			List<SearchIndexSystemInfo> list2 = indexSystemMerger.Merge(GenerateDefaults(newTopology), list, Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetPartitions(newTopology)).ToList();
			RepartitionInfo.ResetCancelingRepartitioning();
			long lastIndexConfigChangeTime = LastIndexConfigChangeTime;
			DeleteIndexSystems(indexControllerManagementAgent, list2);
			IndexStatusChangeRequest indexStatusChangeRequest = Manager.SettingsSearchApi.GetIndexStatusChangeRequest();
			ULS.SendTraceTag(2115782u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "after db call, the parameters are: updatePause={0}, pauseVal={1}, updateMaintainSnapshots={2}, maintainSnapshotsVal={3}, resetIndex={4}", indexStatusChangeRequest.updatePause, indexStatusChangeRequest.pauseVal, indexStatusChangeRequest.updateMaintainSnapshots, indexStatusChangeRequest.maintainSnapshotsVal, indexStatusChangeRequest.resetIndex);
			List<string> list3 = FindIndexSystemsToRepartition(indexControllerManagementAgent, list, list2);
			if (indexStatusChangeRequest.resetIndex)
			{
				ResetIndexSystems(indexControllerManagementAgent, list2, newTopology.TenantDatabaseRepository);
			}
			try
			{
				if (RepartitionInfo.IsRepartitioningOngoing)
				{
					CompleteRepartitioning(newTopology, list2, indexStatusChangeRequest, schema);
				}
				List<string> enumerable = CreateMissingIndexSystems(indexControllerManagementAgent, newTopology, list2, indexStatusChangeRequest, schema);
				HashSet<string> hashSet = new HashSet<string>();
				hashSet.AddAll(enumerable);
				hashSet.AddAll(list3);
				UpdateIndexSystems(indexControllerManagementAgent, previousTopology, newTopology, list2, list, indexStatusChangeRequest, lastIndexConfigChangeTime, hashSet, schema);
				indexSystemMerger.ApplyChanges(indexSystemRepository, list2);
			}
			catch (Exception ex)
			{
				if (rethrowExceptions)
				{
					throw;
				}
				ULS.SendTraceTag(2142484u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Problem when updating index: {0} with stacktrace: {1}", ex.Message, ex.StackTrace);
			}
			CheckPauseCompletion(indexControllerManagementAgent, list2);
			foreach (SearchIndexSystemInfo item in list2)
			{
				if (list3.Contains(item.IndexSystemName))
				{
					Repartition(indexControllerManagementAgent, previousTopology, newTopology, item, indexStatusChangeRequest, schema);
				}
			}
			using Microsoft.Office.Server.Search.TenantMapping.TenantMappingAdminComponents components = new Microsoft.Office.Server.Search.TenantMapping.TenantMappingAdminComponents(Manager.SearchApplicationAccessor, tenantDatabase, config, indexSystemRepository);
			tenantPartitioningState = TenantPartitioningSynchronizeTasks.DoIteration(components, tenantPartitioningState);
		}
	}

	private void UpdateSchemaConfiguration(Lazy<IndexSystemSchema> schema)
	{
		DateTime lastSchemaChangeTime = LastSchemaChangeTime;
		DateTime lastModifiedTime = searchSchemaDatabase.GetLastModifiedTime();
		if (lastModifiedTime < lastSchemaChangeTime)
		{
			ULS.SendTraceTag(6328918u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Schema has changed, will trigger update. Timestamp in schema DB is {0} ({1}), timestamp in schema configuration table is {2} ({3})", lastSchemaChangeTime, lastSchemaChangeTime.Ticks, lastModifiedTime, lastModifiedTime.Ticks);
			WriteSchemaToDatabase(schema.Value, lastSchemaChangeTime);
		}
		else
		{
			ULS.SendTraceTag(6328919u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Schema has NOT changed. Timestamp in schema DB is {0} ({1}), timestamp in schema configuration table is {2} ({3})", lastSchemaChangeTime, lastSchemaChangeTime.Ticks, lastModifiedTime, lastModifiedTime.Ticks);
		}
	}

	private void DeleteIndexSystems(IIndexControllerManagementAgent agent, IList<SearchIndexSystemInfo> indexSystems)
	{
		IEnumerable<string> indexSystemNames = agent.IndexSystemNames;
		IList<string> list = new List<string>();
		foreach (string item in indexSystemNames)
		{
			if (ShouldDeleteIndexSystem(item, indexSystems))
			{
				list.Add(item);
			}
		}
		if (list.Count > 0)
		{
			int handle = agent.DeleteIndexSystems(list.ToArray());
			WaitForHandle(agent, handle);
			ActivateUpdates();
		}
	}

	internal void ResetIndexSystems(IIndexControllerManagementAgent agent, IEnumerable<SearchIndexSystemInfo> indexSystemInfos, ITenantDatabaseRepository tenants)
	{
		IList<string> list = new List<string>();
		List<string> source = agent.IndexSystemNames.ToList();
		foreach (SearchIndexSystemInfo indexSystemInfo in indexSystemInfos)
		{
			Func<string, bool> predicate = (string x) => x.Equals(indexSystemInfo.IndexSystemName);
			if (source.Any(predicate))
			{
				ULS.SendTraceTag(2212320u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "[IndexSystem: {0}] Resetting index in synchronizer.", indexSystemInfo.IndexSystemName);
				list.Add(indexSystemInfo.IndexSystemName);
			}
		}
		try
		{
			int handle = agent.ResetIndexSystems(list.ToArray());
			WaitForHandle(agent, handle);
			ActivateUpdates();
			ULS.SendTraceTag(2212322u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Setting the reset index is done in the synchronizer.");
			Manager.SearchApplicationAccessor.SettingsSearchApi.IndexResetRequestCompleted();
			tenants[IndexSystemIndexType.FastServer].Clear();
			tenants[IndexSystemIndexType.GraphServer].Clear();
		}
		catch (Exception ex)
		{
			if (rethrowExceptions)
			{
				throw;
			}
			ULS.SendTraceTag(2212321u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "[IndexSystems: {0}] Attempt at resetting indexes failed with message: {1}", string.Join(", ", list), ex.Message);
		}
	}

	private void CompleteRepartitioning(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology, List<SearchIndexSystemInfo> indexSystemInfos, IndexStatusChangeRequest indexStatus, Lazy<IndexSystemSchema> schema)
	{
		ULS.SendTraceTag(2488162u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Completing configuration update for a previously completed/failed repartitioning operation");
		IndexSystemModel[] array = new IndexSystemModel[indexSystemInfos.Count];
		for (int i = 0; i < indexSystemInfos.Count; i++)
		{
			SearchIndexSystemInfo indexSystemInfo = indexSystemInfos[i];
			array[i] = GetModel(indexSystemInfo, schema, newTopology, indexStatus.maintainSnapshotsVal > 0, indexStatus.pauseVal > 0);
		}
		PostCommitOperations(array, newTopology);
	}

	private List<string> CreateMissingIndexSystems(IIndexControllerManagementAgent agent, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology, IEnumerable<SearchIndexSystemInfo> indexSystemInfos, IndexStatusChangeRequest indexStatus, Lazy<IndexSystemSchema> schema)
	{
		IList<IndexSystemModel> list = new List<IndexSystemModel>();
		List<string> source = agent.IndexSystemNames.ToList();
		foreach (SearchIndexSystemInfo indexSystemInfo in indexSystemInfos)
		{
			Func<string, bool> predicate = (string x) => x.Equals(indexSystemInfo.IndexSystemName);
			if (!source.Any(predicate))
			{
				ULS.SendTraceTag(2115788u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "[IndexSystem: {0}] Not found. Creating new model", indexSystemInfo.IndexSystemName);
				list.Add(GetModel(indexSystemInfo, schema, newTopology, indexStatus.maintainSnapshotsVal > 0, indexStatus.pauseVal > 0));
			}
		}
		if (list.Count > 0)
		{
			int handle = agent.CreateIndexSystems(list.ToArray(), null);
			WaitForHandle(agent, handle);
			agent.GetBoolReturnValue(handle);
			ActivateUpdates();
		}
		return list.Select((IndexSystemModel m) => m.Name).ToList();
	}

	private void UpdateIndexSystems(IIndexControllerManagementAgent agent, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology, List<SearchIndexSystemInfo> indexSystemInfos, List<SearchIndexSystemInfo> previousIndexSystemInfos, IndexStatusChangeRequest indexStatus, long lastChangeTime, HashSet<string> indexSystemsToIgnore, Lazy<IndexSystemSchema> schema)
	{
		ULS.SendTraceTag(2115785u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Checking whether index systems need to be updated (time={0}, maintainSnapshots={1}, paused={2}, connectionString={3})", lastChangeTime, indexStatus.maintainSnapshotsVal, indexStatus.pauseVal, Manager.SearchAdminDatabaseConnectionString);
		IList<string> list = agent.NeedUpdateForIndexSystems(indexSystemInfos.Select((SearchIndexSystemInfo i) => new IndexSystemUpdateState(i.IndexSystemName, lastChangeTime, indexStatus.maintainSnapshotsVal > 0, indexStatus.pauseVal > 0, Manager.SearchAdminDatabaseConnectionString)).ToList());
		List<IndexSystemModel> list2 = new List<IndexSystemModel>();
		foreach (SearchIndexSystemInfo indexSystemInfo in indexSystemInfos.Where((SearchIndexSystemInfo i) => !indexSystemsToIgnore.Contains(i.IndexSystemName)))
		{
			IndexSystemModel model = GetModel(indexSystemInfo, schema, newTopology, indexStatus.maintainSnapshotsVal > 0, indexStatus.pauseVal > 0);
			if (list.Contains(indexSystemInfo.IndexSystemName))
			{
				ULS.SendTraceTag(6423757u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Index system {0} needs update because lastChangeTime/maintainSnapshots/pause/connectionString has changed", indexSystemInfo.IndexSystemName);
				model.LastUpdated = lastChangeTime;
				list2.Add(model);
			}
			else if (previousTopology != null)
			{
				IndexSystemModel obj = null;
				SearchIndexSystemInfo searchIndexSystemInfo = previousIndexSystemInfos.FirstOrDefault((SearchIndexSystemInfo x) => x.IndexSystemName.Equals(indexSystemInfo.IndexSystemName));
				if (searchIndexSystemInfo != null)
				{
					obj = GetModel(searchIndexSystemInfo, schema, previousTopology, indexStatus.maintainSnapshotsVal > 0, indexStatus.pauseVal > 0);
				}
				else
				{
					ULS.SendTraceTag(6651914u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Index system {0} was not found in previous topology, marking for update", indexSystemInfo.IndexSystemName);
				}
				if (!model.Equals(obj))
				{
					ULS.SendTraceTag(6423758u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Index system {0} needs update because the index system model has changed", indexSystemInfo.IndexSystemName);
					list2.Add(model);
				}
			}
		}
		ULS.SendTraceTag(2115786u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Index systems that need update: [{0}]", string.Join(", ", list2.Select((IndexSystemModel m) => m.Name)));
		if (list2.Count > 0)
		{
			int handle = agent.UpdateIndexSystems(list2.ToArray());
			WaitForHandle(agent, handle);
			if (agent.GetBoolReturnValue(handle))
			{
				ActivateUpdates();
			}
		}
		ULS.SendTraceTag(2115789u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Setting that pause is applied with maintainsnapshotsVal={0} and pauseVal={1}", indexStatus.maintainSnapshotsVal, indexStatus.pauseVal);
		Manager.SettingsSearchApi.IndexPauseChangeRequestApplied(indexStatus.maintainSnapshotsVal, indexStatus.pauseVal);
	}

	private void CheckPauseCompletion(IIndexControllerManagementAgent agent, IEnumerable<SearchIndexSystemInfo> indexSystemInfos)
	{
		IsPausingCompletionExpected isPausingCompletionExpected = Manager.SettingsSearchApi.IndexIsPauseCompletionExpected();
		ULS.SendTraceTag(2115790u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Checked whether pause is expected. Return values are: isMaintainSnapshotCompletionExpected={0}, isMaintainSnapshoting={1}, isPauseCompletionExpected={2}, isPausing={3}, currentPauseReasong={4}", isPausingCompletionExpected.isMaintainSnapshotsCompletionExpected, isPausingCompletionExpected.isMaintainSnapshoting, isPausingCompletionExpected.isPauseCompletionExpected, isPausingCompletionExpected.isPausing, isPausingCompletionExpected.currentPauseReasons);
		if (isPausingCompletionExpected.isMaintainSnapshotsCompletionExpected)
		{
			if (isPausingCompletionExpected.isMaintainSnapshoting)
			{
				if (indexSystemInfos.All((SearchIndexSystemInfo x) => agent.IsMaintainSnapshots(x.IndexSystemName)))
				{
					Manager.SettingsSearchApi.IndexPauseChangeRequestCompleted(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_MASTER_MERGE);
					ULS.SendTraceTag(2115793u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "The synchronizer is now done processing the maintain snapshots request.");
				}
			}
			else if (indexSystemInfos.All((SearchIndexSystemInfo x) => agent.IsReleaseSnapshots(x.IndexSystemName)))
			{
				Manager.SettingsSearchApi.IndexPauseChangeRequestCompleted(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_MASTER_MERGE);
				ULS.SendTraceTag(2115794u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "The synchronizer is now done processing the release snapshots request.");
			}
		}
		if (!isPausingCompletionExpected.isPauseCompletionExpected)
		{
			return;
		}
		if (isPausingCompletionExpected.isPausing)
		{
			if ((isPausingCompletionExpected.currentPauseReasons == 2) ? indexSystemInfos.All((SearchIndexSystemInfo x) => agent.IsPausedForBackup(x.IndexSystemName)) : indexSystemInfos.All((SearchIndexSystemInfo x) => agent.IsPaused(x.IndexSystemName)))
			{
				Manager.SearchApplicationAccessor.SettingsSearchApi.IndexPauseChangeRequestCompleted(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS);
				ULS.SendTraceTag(2115791u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "The synchronizer is now done processing the pause request.");
			}
		}
		else if (indexSystemInfos.All((SearchIndexSystemInfo x) => agent.IsResumed(x.IndexSystemName)))
		{
			Manager.SearchApplicationAccessor.SettingsSearchApi.IndexPauseChangeRequestCompleted(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS);
			ULS.SendTraceTag(2115792u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "The synchronizer is now done processing the resume request.");
		}
	}

	private bool NeedRepartitioning(IIndexControllerManagementAgent agent, SearchIndexSystemInfo indexSystem, IEnumerable<SearchIndexSystemInfo> existingIndexSystems)
	{
		try
		{
			foreach (SearchIndexSystemInfo existingIndexSystem in existingIndexSystems)
			{
				if (existingIndexSystem.Ordinal == indexSystem.Ordinal && existingIndexSystem.Type == indexSystem.Type && existingIndexSystem.IndexPartitions.Count < indexSystem.IndexPartitions.Count)
				{
					return !agent.IsEmptyIndex(existingIndexSystem.IndexSystemName);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4468825u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Failed: " + ex);
		}
		return false;
	}

	private List<string> FindIndexSystemsToRepartition(IIndexControllerManagementAgent agent, List<SearchIndexSystemInfo> previousIndexSystems, List<SearchIndexSystemInfo> newIndexSystems)
	{
		List<string> list = new List<string>();
		foreach (SearchIndexSystemInfo newIndexSystem in newIndexSystems)
		{
			try
			{
				if (NeedRepartitioning(agent, newIndexSystem, previousIndexSystems))
				{
					list.Add(newIndexSystem.IndexSystemName);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2454753u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "[IndexSystem: {0}] Got exception while checking for repartitioning: {1} with stacktrace: {2}", newIndexSystem.IndexSystemName, ex.Message, ex.StackTrace);
				throw;
			}
		}
		return list;
	}

	private void Repartition(IIndexControllerManagementAgent agent, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology, SearchIndexSystemInfo indexSystemInfo, IndexStatusChangeRequest indexStatus, Lazy<IndexSystemSchema> schema)
	{
		if (!Manager.SettingsSearchApi.IsIndexPauseCompleted(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, 512))
		{
			throw new SystemException("[IndexSystem: {0}] System is unpaused when initiating index repartitioning.");
		}
		IndexSystemModel model = GetModel(indexSystemInfo, schema, newTopology, indexStatus.maintainSnapshotsVal > 0, pause: true);
		ULS.SendTraceTag(2168330u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "[IndexSystem: {0}] Initiating index data repartitioning", model.Name);
		RepartitionInfo.ResetCancelingRepartitioning();
		ISearchTopologyActivationInfo searchTopologyActivationInfo = activationInfoFactory.Create();
		searchTopologyActivationInfo.SetActivationMarker(SearchTopologyActivationMarkers.IndexRedistributeDataStarted);
		RepartitionInfo.SetOngoingRepartitioning();
		int handle = agent.InitiateRepartitioning(model);
		WaitForHandle(agent, handle);
		ActivateUpdates();
		int num = WaitForRepartitioningToComplete(previousTopology, newTopology, model.Name);
		indexStatus = Manager.SettingsSearchApi.GetIndexStatusChangeRequest();
		IndexSystemModel model2 = GetModel(indexSystemInfo, schema, newTopology, indexStatus.maintainSnapshotsVal > 0, indexStatus.pauseVal > 0);
		switch (num)
		{
		case 100:
			ULS.SendTraceTag(2168333u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "[IndexSystem: {0}] Index data repartitioning completed in the index components for index system ", model2.Name);
			PostCommitOperations(new IndexSystemModel[1] { model2 }, newTopology);
			break;
		case -1:
			ULS.SendTraceTag(2168334u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "[IndexSystem: {0}] Index data repartitioning failed for index system ", model2.Name);
			AbortStep(model2, newTopology);
			throw new SystemException($"[IndexSystem: {indexSystemInfo.IndexSystemName}] Redistribution of data failed for Index components.");
		case -2:
			ULS.SendTraceTag(2168335u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "[IndexSystem: {0}] Index data repartitioning failed", indexSystemInfo.IndexSystemName);
			AbortStep(model2, newTopology);
			throw new SystemException($"[IndexSystem: {indexSystemInfo.IndexSystemName}] Redistribution of data failed due to internal problem in the index controller.");
		}
	}

	private void AbortStep(IndexSystemModel model, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology)
	{
		ISearchTopologyActivationInfo searchTopologyActivationInfo = activationInfoFactory.Create();
		if (searchTopologyActivationInfo.ActivationFailurePoint >= SearchTopologyActivationMarkers.IndexRedistributeDataCommitReady)
		{
			PostCommitOperations(new IndexSystemModel[1] { model }, topology);
			return;
		}
		IIndexControllerManagementAgent indexControllerManagementAgent = GetIndexControllerManagementAgent(topology);
		int handle = indexControllerManagementAgent.AbortRepartitioning(model.Name);
		WaitForHandle(indexControllerManagementAgent, handle);
		ActivateUpdates();
		RepartitionInfo.ResetOngoingRepartitioning();
	}

	private void PostCommitOperations(IndexSystemModel[] models, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology)
	{
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		AbstractSystemClient abstractSystemClient = null;
		while (true)
		{
			try
			{
				abstractSystemClient = Manager.GetSystemClient();
				IIndexControllerManagementAgent indexControllerManagementAgent = GetIndexControllerManagementAgent(topology);
				foreach (IndexSystemModel model in models)
				{
					indexControllerManagementAgent.RepartitioningComplete(model);
				}
				int handle = indexControllerManagementAgent.UpdateIndexSystems(models);
				WaitForHandle(indexControllerManagementAgent, handle);
				ActivateUpdates();
				RepartitionInfo.ResetOngoingRepartitioning();
				break;
			}
			catch (ThreadAbortException)
			{
			}
			catch (OutOfMemoryException)
			{
				throw;
			}
			catch (Exception)
			{
				if (rethrowExceptions)
				{
					throw;
				}
				ULS.SendTraceTag(2488192u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Failure in performing configuration update after repartitioning completed on Index components, retrying in 10 seconds");
				if (stopwatch.ElapsedMilliseconds > 600000)
				{
					ULS.SendTraceTag(2488193u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Failed performing configuration update after repartitioning completed on Index components after trying for 10 minutes, will be retried again later");
					break;
				}
			}
			finally
			{
				abstractSystemClient?.Disconnect();
			}
			Sleep(TimeSpan.FromSeconds(10.0));
		}
	}

	private int WaitForRepartitioningToComplete(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology, string indexSystemName)
	{
		Sleep(TimeSpan.FromSeconds(10.0));
		while (true)
		{
			int currentRepartitionState = GetCurrentRepartitionState(newTopology, indexSystemName);
			switch (currentRepartitionState)
			{
			case 1:
			{
				ULS.SendTraceTag(2488194u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Index data repartitioning is about to start a irreversible commit");
				if (RepartitionInfo.IsRepartitioningCanceling)
				{
					ULS.SendTraceTag(2488195u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Cancelling repartitioning because of a previously placed request");
					return -1;
				}
				IIndexControllerManagementAgent indexControllerManagementAgent = GetIndexControllerManagementAgent(newTopology);
				ISearchTopologyActivationInfo searchTopologyActivationInfo = activationInfoFactory.Create();
				searchTopologyActivationInfo.SetActivationMarker(SearchTopologyActivationMarkers.IndexRedistributeDataCommitReady);
				ULS.SendTraceTag(2488196u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Signaling the repartitioning process to start the commit phase");
				indexControllerManagementAgent.StartRepartitionCommitPhase(indexSystemName);
				Sleep(TimeSpan.FromMinutes(1.0));
				break;
			}
			default:
				return currentRepartitionState;
			case 0:
				ULS.SendTraceTag(2168336u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Index data repartitioning in progress. Will continue polling.");
				Sleep(TimeSpan.FromMinutes(1.0));
				break;
			}
		}
	}

	private int GetCurrentRepartitionState(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology, string indexSystemName)
	{
		Exception exception = null;
		int num = 20;
		for (int i = 1; i <= num; i++)
		{
			try
			{
				IIndexControllerManagementAgent indexControllerManagementAgent = GetIndexControllerManagementAgent(topology);
				int repartitioningState = indexControllerManagementAgent.GetRepartitioningState(indexSystemName);
				if (repartitioningState != -2)
				{
					return repartitioningState;
				}
				if (repartitioningState == -2 && i == num)
				{
					return -2;
				}
			}
			catch (Exception ex)
			{
				if (rethrowExceptions)
				{
					throw;
				}
				exception = ex;
			}
			Sleep(TimeSpan.FromSeconds(30.0));
		}
		throw exception.PreserveStackTrace();
	}

	internal void WaitForHandle(IIndexControllerManagementAgent agent, int handle)
	{
		TimeSpan timeSpan = MinWaitIntervalAgentOperations;
		do
		{
			Sleep(timeSpan);
			timeSpan += timeSpan;
			if (timeSpan > MaxWaitIntervalAgentOperations)
			{
				timeSpan = MaxWaitIntervalAgentOperations;
			}
		}
		while (!agent.IsFinished(handle));
	}

	internal IndexSystemModel GetModel(SearchIndexSystemInfo indexSystemInfo, Lazy<IndexSystemSchema> schema, ISearchTopology topology, bool maintainSnapshots, bool pause)
	{
		IndexSystemModel indexSystemModel = indexSystemModelFactory.CreateModel(indexSystemInfo, maintainSnapshots, pause);
		IEnumerable<IIndexComponent> indexComponents = topology.GetComponents().OfType<IIndexComponent>();
		indexSystemModel.Topology = Microsoft.Office.Server.Search.Administration.Topology.IndexTopologyBuilder.BuildRowColumnTopology(indexSystemInfo, indexComponents);
		indexSystemModel.NodeOptions = Microsoft.Office.Server.Search.Administration.Topology.IndexTopologyBuilder.GetNodeOptions(indexSystemInfo, indexComponents);
		indexSystemModel.Schema = null;
		indexSystemModel.CompressedSchema = null;
		indexSystemModel.SearchAdminDatabaseConnectionString = Manager.SearchAdminDatabaseConnectionString;
		ULS.SendTraceTag(6324291u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Setting SearchAdminDatabaseConnectionString for index system {0}: {1}", indexSystemInfo.IndexSystemName, indexSystemModel.SearchAdminDatabaseConnectionString);
		return indexSystemModel;
	}

	internal IIndexClusterManagementAgent GetIndexClusterManagementAgent(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology)
	{
		return new ClusterAgentWrapper(topology, Manager);
	}

	internal IIndexControllerManagementAgent GetIndexControllerManagementAgent(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology)
	{
		return new Microsoft.Office.Server.Search.Administration.Topology.IndexControllerManagementAgentWrapper(topology, Manager);
	}

	private bool ShouldDeleteIndexSystem(string indexSystem, IEnumerable<SearchIndexSystemInfo> newIndexSystems)
	{
		return !newIndexSystems.Any((SearchIndexSystemInfo x) => x.IndexSystemName.Equals(indexSystem));
	}

	private void WriteSchemaToDatabase(IndexSystemSchema schema, DateTime lastModifiedTime)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(5298010u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Write schema, called from " + Environment.StackTrace);
		}
		byte[] array = SchemaCompressor.CompressSchemaBytes(schema);
		int maxVersionsToKeep = (int)Manager.InternalSearchApplication.GetSetting("Schema:" + Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_SchemaCatalog_VersionsToKeep);
		ULS.SendTraceTag(5298011u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Storing schema configuration in database, {0} bytes, last modified {1} ({2})", array.Length, lastModifiedTime, lastModifiedTime.Ticks);
		DateTime utcNow = DateTime.UtcNow;
		searchSchemaDatabase.SetSchema(array, lastModifiedTime, maxVersionsToKeep);
		ULS.SendTraceTag(5298012u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Storing schema configuration in database took {0} ms", (int)(DateTime.UtcNow - utcNow).TotalMilliseconds);
	}
}
