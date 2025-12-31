using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Ceres.HostController.WcfClient;
using Microsoft.Ceres.HostController.WcfTypes;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.Topology;

[Guid("CFC3FF58-BA0C-4FAF-88DA-7751C38A7327")]
internal sealed class SearchTopologyRemoveAllNodesJobDefinition : SPJobDefinition
{
	[Persisted]
	private string systemName;

	public SearchTopologyRemoveAllNodesJobDefinition()
	{
	}

	public SearchTopologyRemoveAllNodesJobDefinition(string systemName, SPServer server)
		: base(GetJobName(systemName), SearchService.Service, server, SPJobLockType.None)
	{
		this.systemName = systemName;
		base.Title = GetJobTitle(systemName);
		base.Name = GetJobName(systemName);
	}

	public override void Execute(Guid contentDbId)
	{
		ULS.SendTraceTag(1861572u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Removing all nodes under system '{0}'", systemName);
		ULS.SendTraceTag(1861573u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "Timer-RunCleanupAllActiveNodes - Trying to acquire lock [SearchTopology.StaticMutex]");
		lock (Microsoft.Office.Server.Search.Administration.Topology.SearchTopology.StaticMutex)
		{
			ULS.SendTraceTag(1861574u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "Timer-RunCleanupAllActiveNodes - Got the lock [SearchTopology.StaticMutex]");
			bool cleanupCompletelySuccessful = true;
			SPServerCollection servers = SPFarm.Local.Servers;
			Parallel.ForEach(servers, delegate(SPServer farmServer)
			{
				try
				{
					SearchRuntimeServiceInstance serviceInstanceOnServer = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstanceOnServer<SearchRuntimeServiceInstance>(farmServer.Name);
					if (serviceInstanceOnServer == null || serviceInstanceOnServer.Status != SPObjectStatus.Online)
					{
						ULS.SendTraceTag(1861575u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "HostController Service not found or not provisioned in server {0}", farmServer.Name);
						return;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1861576u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Could not find HostController Service in server {0}. Skipping the server. {1}", farmServer.Name, ex);
					return;
				}
				ULS.SendTraceTag(1861577u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Connecting to Server {0}", farmServer.Name);
				WcfHostControllerClient wcfHostControllerClient = null;
				try
				{
					wcfHostControllerClient = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.ConnectHostController(farmServer.Name);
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
					ULS.SendExceptionTag(1861582u, ULSCat.msoulscat_SEARCH_Admin, ex4, "Failed to connect to Host Controller in server {0}", farmServer.Name);
					cleanupCompletelySuccessful = false;
				}
				try
				{
					if (wcfHostControllerClient != null)
					{
						IHostController hostController = wcfHostControllerClient.HostController;
						hostController.RemoveSystem(systemName);
					}
					else
					{
						cleanupCompletelySuccessful = false;
					}
				}
				catch (ThreadAbortException)
				{
				}
				catch (OutOfMemoryException)
				{
					throw;
				}
				catch (Exception ex7)
				{
					ULS.SendExceptionTag(2412562u, ULSCat.msoulscat_SEARCH_Admin, ex7, "Failed to completely remove all node folders in the system {0} in server {1}", systemName, farmServer.Name);
					cleanupCompletelySuccessful = false;
				}
				finally
				{
					wcfHostControllerClient?.Dispose();
				}
			});
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesReturnValueData.DeleteExistingObject(systemName);
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesReturnValueData instance = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesReturnValueData.GetInstance(systemName);
			instance.ReturnValue = cleanupCompletelySuccessful;
			instance.Update();
		}
		ULS.SendTraceTag(1861583u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "Timer-RunCleanupAllActiveNodes - Released the lock [SearchTopology.StaticMutex]");
	}

	public static Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesJobDefinition GetJob(string systemName)
	{
		return SearchService.Service.JobDefinitions.GetValue<Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesJobDefinition>(GetJobName(systemName));
	}

	public void DeleteJob()
	{
		Delete();
		Unprovision();
		Uncache();
	}

	public static string GetJobName(string systemName)
	{
		return "Search-Topology-RemoveAllNodesJob-" + systemName;
	}

	public static string GetJobTitle(string systemName)
	{
		return "Search-Topology-RemoveAllNodesTimerJobName-" + systemName;
	}
}
