using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.ServiceModel;
using System.Threading;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Ceres.CoreServices.Admin;
using Microsoft.Ceres.CoreServices.Tools.Management.SystemController;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Ceres.SearchCore.Admin.Model;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class IndexControllerManagementAgentWrapper : IIndexControllerManagementAgent, INodeOperationsManagementAgent, IIndexManagement, IAsyncOperations, IIndexBackupRestore, IIndexRepartitioning, IIndexDiagnostics
{
	private readonly Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology;

	private readonly Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager;

	private readonly TimeSpan defaultRetryTimeout = TimeSpan.FromSeconds(3.0);

	private readonly TimeSpan defaultConstSleepTime = TimeSpan.FromMilliseconds(100.0);

	private readonly TimeSpan defaultMaxSleepTime = TimeSpan.FromMilliseconds(1000.0);

	public IEnumerable<string> IndexSystemNames => RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.IndexSystemNames);

	public IEnumerable<string> NodeNames => RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.NodeNames);

	public IndexControllerManagementAgentWrapper(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology, Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager)
	{
		this.topology = topology;
		this.manager = manager;
	}

	private void RetryWhileNoEndPoint(Action<IIndexControllerManagementAgent> action)
	{
		RetryWhileNoEndPoint(delegate(IIndexControllerManagementAgent agent)
		{
			action(agent);
			return 0;
		});
	}

	private T RetryWhileNoEndPoint<T>(Func<IIndexControllerManagementAgent, T> action)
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
				IIndexControllerManagementAgent indexControllerManagementAgent = manager.GetIndexControllerManagementAgent(adminAgentName);
				return action(indexControllerManagementAgent);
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
			ULS.SendTraceTag(5022882u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Connection problems with index controller. Sleeping {0} ms before next retry.", new object[1] { timeSpan }));
			ULS.SendTraceTag(5022883u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Exception from WCF connection/call: {0}.", new object[1] { ex.Message }));
			Thread.Sleep(timeSpan);
			num++;
		}
		throw ex.PreserveStackTrace();
	}

	public string AddNode()
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.AddNode());
	}

	public string AddNamedNode(string node)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.AddNamedNode(node));
	}

	public void RemoveNode(string node)
	{
		RetryWhileNoEndPoint(delegate(IIndexControllerManagementAgent agent)
		{
			agent.RemoveNode(node);
		});
	}

	public int PushConfiguration()
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.PushConfiguration());
	}

	public bool NodeOperationFinished(int handle)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.NodeOperationFinished(handle));
	}

	public bool IsFinished(int handle)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.IsFinished(handle));
	}

	public int GetIntReturnValue(int handle)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetIntReturnValue(handle));
	}

	public long GetLongReturnValue(int handle)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetLongReturnValue(handle));
	}

	public bool GetBoolReturnValue(int handle)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetBoolReturnValue(handle));
	}

	public int CreateIndexSystem(IndexSystemModel model, string nodeName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.CreateIndexSystem(model, nodeName));
	}

	public int CreateIndexSystems(IndexSystemModel[] models, string nodeName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.CreateIndexSystems(models, nodeName));
	}

	public int NeedUpdateForIndexSystem(string name, long latestTimeStamp, bool maintainSnapshotsValue, bool pauseValue)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.NeedUpdateForIndexSystem(name, latestTimeStamp, maintainSnapshotsValue, pauseValue));
	}

	public IList<string> NeedUpdateForIndexSystems(IList<IndexSystemUpdateState> indexSystems)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.NeedUpdateForIndexSystems(indexSystems));
	}

	public int NeedToUpdateConfiguration(string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.NeedToUpdateConfiguration(indexSystemName));
	}

	public int UpdateIndexSystem(IndexSystemModel model)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.UpdateIndexSystem(model));
	}

	public int UpdateIndexSystems(IndexSystemModel[] models)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.UpdateIndexSystems(models));
	}

	public int DeleteIndexSystem(string name)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.DeleteIndexSystem(name));
	}

	public int DeleteIndexSystems(string[] names)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.DeleteIndexSystems(names));
	}

	public int ResetIndexSystem(string name)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.ResetIndexSystem(name));
	}

	public int ResetIndexSystems(string[] names)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.ResetIndexSystems(names));
	}

	public IEnumerable<string> NodeIndexSystemNames(string node)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.NodeIndexSystemNames(node));
	}

	public IEnumerable<string> IndexSystemNodes(string name)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.IndexSystemNodes(name));
	}

	public IndexSystemModel GetIndexSystemModel(string name)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetIndexSystemModel(name));
	}

	public IList<IndexSystemModel> GetIndexSystemModels(string[] names)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetIndexSystemModels(names));
	}

	public IndexSystemModel CreateIndexSystemModel(string name, string modelTemplate)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.CreateIndexSystemModel(name, modelTemplate));
	}

	public string GetIndexWriterFlow(string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetIndexWriterFlow(indexSystemName));
	}

	public IndexSystemState GetIndexSystemState(string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetIndexSystemState(indexSystemName));
	}

	public ulong GetTenantSize(Guid tenantId, string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetTenantSize(tenantId, indexSystemName));
	}

	public IList<TenantSize> GetAllTenantsSize()
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetAllTenantsSize());
	}

	public IList<TenantSize> GetTenantSizesForIndexSystem(string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetTenantSizesForIndexSystem(indexSystemName));
	}

	public IList<TenantSize> GetTopNTenantsSize(int n)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetTopNTenantsSize(n));
	}

	public ulong GetDocumentCount()
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetDocumentCount());
	}

	public long[] GetDocumentIdentifiers(long firstIdentifier)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetDocumentIdentifiers(firstIdentifier));
	}

	public ActorIdentifiers GetActorIdentifiers(long firstIdentifier)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetActorIdentifiers(firstIdentifier));
	}

	public List<Edge> GetActions(long actorId, Guid tenantId)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetActions(actorId, tenantId));
	}

	public string StartFirstPhase(string indexSystemName, string directory)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.StartFirstPhase(indexSystemName, directory));
	}

	public string StartFirstPhaseP2P(string indexSystemName, string handle, IList<string> directories)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.StartFirstPhaseP2P(indexSystemName, handle, directories));
	}

	public int ProgressFirstPhase(string handle)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.ProgressFirstPhase(handle));
	}

	public void StartSecondPhase(string handle)
	{
		RetryWhileNoEndPoint(delegate(IIndexControllerManagementAgent agent)
		{
			agent.StartSecondPhase(handle);
		});
	}

	public int ProgressSecondPhase(string handle)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.ProgressSecondPhase(handle));
	}

	public void AbortBackup(string handle)
	{
		RetryWhileNoEndPoint(delegate(IIndexControllerManagementAgent agent)
		{
			agent.AbortBackup(handle);
		});
	}

	public long DiskSize(string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.DiskSize(indexSystemName));
	}

	public IEnumerable<string> DiskLocations(string host)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.DiskLocations(host));
	}

	public string Restore(string indexSystemName, string directory, bool allReplicas, bool allowMove)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.Restore(indexSystemName, directory, allReplicas, allowMove));
	}

	public int ProgressRestore(string handle)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.ProgressRestore(handle));
	}

	public bool IsPaused(string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.IsPaused(indexSystemName));
	}

	public bool IsPausedForBackup(string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.IsPausedForBackup(indexSystemName));
	}

	public bool IsResumed(string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.IsResumed(indexSystemName));
	}

	public bool IsMaintainSnapshots(string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.IsMaintainSnapshots(indexSystemName));
	}

	public bool IsReleaseSnapshots(string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.IsReleaseSnapshots(indexSystemName));
	}

	public bool IsEmptyIndex(string indexSystemName)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.IsEmptyIndex(indexSystemName));
	}

	public int InitiateRepartitioning(IndexSystemModel model)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.InitiateRepartitioning(model));
	}

	public int GetRepartitioningState(string name)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.GetRepartitioningState(name));
	}

	public void StartRepartitionCommitPhase(string name)
	{
		RetryWhileNoEndPoint(delegate(IIndexControllerManagementAgent agent)
		{
			agent.StartRepartitionCommitPhase(name);
		});
	}

	public void RepartitioningComplete(IndexSystemModel model)
	{
		RetryWhileNoEndPoint(delegate(IIndexControllerManagementAgent agent)
		{
			agent.RepartitioningComplete(model);
		});
	}

	public int AbortRepartitioning(string name)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.AbortRepartitioning(name));
	}

	public int ForceCheckpoint(string indexSystem)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent agent) => agent.ForceCheckpoint(indexSystem));
	}
}
