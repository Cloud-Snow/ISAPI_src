using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.ServiceModel;
using System.Threading;
using Microsoft.Ceres.CoreServices.Admin;
using Microsoft.Ceres.CoreServices.Services.HealthCheck;
using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.HostController.WcfClient;
using Microsoft.Ceres.HostController.WcfTypes;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class ApplicationAdminLayer
{
	public const int NodeActionTimeoutMilliseconds = 300000;

	public const int NodeActionSleepMilliseconds = 5000;

	private readonly IDictionary<Guid, WcfHostControllerClient> hostControllers = new Dictionary<Guid, WcfHostControllerClient>();

	private readonly Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager manager;

	public SystemClient SystemManager { get; private set; }

	public ApplicationAdminLayer(Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager manager)
	{
		this.manager = manager;
	}

	internal IHostController GetHostController(string serverName, Guid serverId)
	{
		if (!hostControllers.ContainsKey(serverId))
		{
			hostControllers.Add(serverId, Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.ConnectHostController(serverName));
		}
		return hostControllers[serverId].HostController;
	}

	internal IHostController GetHostController(Component component)
	{
		return GetHostController(component.ServerName, component.ServerId);
	}

	internal static bool IsHostControllerRunningOnServer(string serverName)
	{
		try
		{
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.ConnectHostController(serverName).Dispose();
			return true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1127044u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Could not find or connect to hostcontroller on server {0}. Exception: {1}\n{2}", serverName, ex.Message, ex.StackTrace);
			return false;
		}
	}

	internal static void StartHostControllerOnServer(string serverName, bool force = false)
	{
		SearchRuntimeServiceInstance serviceInstanceOnServer = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstanceOnServer<SearchRuntimeServiceInstance>(serverName);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StartServiceInstance(serviceInstanceOnServer, force);
	}

	internal bool IsComponentAdded(Component component)
	{
		return GetHostController(component).GetNodeNames(manager.SystemName).Contains(component.Name);
	}

	internal bool IsComponentStopped(Component component)
	{
		string state = GetHostController(component).GetNodeInformation(manager.SystemName, component.Name).State;
		if (!state.Equals("NotStarted") && !state.Equals("Killed"))
		{
			return state.Equals("Terminated");
		}
		return true;
	}

	internal void StartComponent(Component component)
	{
		try
		{
			IHostController hostController = GetHostController(component);
			string state = hostController.GetNodeInformation(manager.SystemName, component.Name).State;
			if (!state.Equals(NodeState.Running.ToString()) && !state.Equals(NodeState.Registering.ToString()) && !state.Equals(NodeState.Configuring.ToString()))
			{
				hostController.StartNode(manager.SystemName, component.Name);
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(594835u, ULSCat.msoulscat_SEARCH_Admin, ex, "Failed to start node {0} on server {1}", component.Name, component.ServerName);
			throw;
		}
	}

	internal void StopComponent(Component component)
	{
		try
		{
			IHostController hostController = GetHostController(component);
			if (!IsComponentStopped(component))
			{
				hostController.ShutdownNode(manager.SystemName, component.Name);
				return;
			}
			ULS.SendTraceTag(2488157u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "Skipped stopping {0} because the comnponent is in Terminated or Terminaing state.", component.Name);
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
			ULS.SendExceptionTag(2488158u, ULSCat.msoulscat_SEARCH_Admin, ex3, "Failed to stop node {0} on server {1}", component.Name, component.ServerName);
			throw;
		}
	}

	internal void RestartComponent(Component component)
	{
		try
		{
			IHostController hostController = GetHostController(component);
			hostController.KillAndRestartNode(manager.SystemName, component.Name);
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
			ULS.SendExceptionTag(2488159u, ULSCat.msoulscat_SEARCH_Admin, ex3, "Failed to kill node {0} for restart on server {1}", component.Name, component.ServerName);
			throw;
		}
	}

	public void Initialize(IEnumerable<Component> adminComponents)
	{
		if (!Reconnect())
		{
			if (manager.SearchApplication.SystemManagerLocations != null && manager.SearchApplication.SystemManagerLocations.Count != 0)
			{
				throw new SearchTopologyActivationException("Unable to connect to primary system manager");
			}
			Component component = adminComponents.First();
			ULS.SendTraceTag(1127045u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "BootStrapping the Admin Component {0} on server {1}", component, component.ServerName);
			SystemManager = BootstrapAdminService(component);
		}
	}

	internal bool Reconnect()
	{
		Disconnect();
		if (manager.SearchApplication.SystemManagerLocations != null && manager.SearchApplication.SystemManagerLocations.Count > 0)
		{
			for (int i = 0; i < 3; i++)
			{
				try
				{
					SystemManager = manager.SearchApplication.GetSystemClient();
					WaitForAdminComponents(SystemManager);
					return true;
				}
				catch (InvalidOperationException ex)
				{
					ULS.SendTraceTag(2208016u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Unable to connect to system client using GetSystemClient(). Exception: {0}\n{1}", ex.Message, ex.StackTrace);
				}
				ULS.SendTraceTag(2446037u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Retrying to connect to client using GetSystemClient(). Retry number : [{0}]", i + 1);
			}
		}
		return false;
	}

	internal void Disconnect()
	{
		if (SystemManager != null)
		{
			SystemManager.Disconnect();
			SystemManager = null;
		}
		foreach (WcfHostControllerClient value in hostControllers.Values)
		{
			value.Dispose();
		}
		hostControllers.Clear();
	}

	public SystemClient BootstrapAdminService(Component component)
	{
		return BootstrapAdminService(component, writeBootstrapConfig: true);
	}

	public SystemClient BootstrapAdminService(Component component, bool writeBootstrapConfig)
	{
		ULS.SendTraceTag(919573u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Bootstrapping admin component {0}", component);
		IHostController hostController = GetHostController(component);
		if (!IsComponentAdded(component))
		{
			NodeProfile nodeProfile = Microsoft.Office.Server.Search.Administration.Topology.AdminBootstrapper.GenerateNodeProfile(component.Name, manager.SystemName);
			nodeProfile.NodeProperties.Add("Managed.Node.SearchServiceApplicationName", manager.SearchApplication.ApplicationName);
			nodeProfile.NodeProperties.Add("Managed.Node.SystemDisplayName", manager.SearchApplication.Id);
			nodeProfile.NodeProperties.Add("Managed.Node.ShutdownOnComponentFailed", true);
			nodeProfile = hostController.DeployNode(nodeProfile);
			if (writeBootstrapConfig)
			{
				CleanExistingConfigs(manager.SearchApplication.ApplicationName);
				Microsoft.Office.Server.Search.Administration.Topology.AdminBootstrapper.PersistBootstrapConfiguration(nodeProfile);
				Microsoft.Office.Server.Search.Administration.Topology.AdminBootstrapper.PersistBootstrapConstellation(nodeProfile);
			}
		}
		SystemClient systemClient = StartAndWaitForSystemManager(component);
		WaitForAdminComponents(systemClient);
		IAdminServiceManagementAgent managementAgentClient = systemClient.GetManagementAgentClient<IAdminServiceManagementAgent>(systemClient.NodeName, "AdminService");
		string uriString = $"net.tcp://{component.ServerName}/ceres/hostcontroller/nettcp";
		managementAgentClient.AddHost(new Uri(uriString));
		return systemClient;
	}

	public static void WaitForAdminComponents(AbstractSystemClient systemClient)
	{
		IAdminServiceManagementAgent adminServiceManagementAgent = null;
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		while (stopwatch.ElapsedMilliseconds <= 60000)
		{
			try
			{
				if (adminServiceManagementAgent == null)
				{
					adminServiceManagementAgent = systemClient.GetManagementAgentClient<IAdminServiceManagementAgent>(systemClient.NodeName, "AdminService");
				}
				Microsoft.Ceres.CoreServices.Admin.NodeInfo nodeInfo = adminServiceManagementAgent.NodeInfo(systemClient.NodeName);
				if (nodeInfo != null && nodeInfo.State == HealthCheckState.Active)
				{
					return;
				}
			}
			catch (CommunicationException ex)
			{
				ULS.SendTraceTag(1413455u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Communication exception while waiting for component {0} to enter state 'Components OK'. Retrying... {1}", systemClient.NodeName, ex);
				adminServiceManagementAgent = null;
			}
			Thread.Sleep(5000);
		}
		ULS.SendTraceTag(1413456u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Component {0} never entered state 'Components OK'.", systemClient.NodeName);
	}

	private SystemClient StartAndWaitForSystemManager(Component component)
	{
		StartComponent(component);
		IHostController hostController = GetHostController(component);
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		while (stopwatch.ElapsedMilliseconds <= 300000 && !(hostController.GetNodeInformation(manager.SystemName, component.Name).State == "Running"))
		{
			Thread.Sleep(5000);
		}
		stopwatch = new Stopwatch();
		stopwatch.Start();
		while (stopwatch.ElapsedMilliseconds <= 300000)
		{
			try
			{
				return manager.SearchApplication.GetSystemClient();
			}
			catch (InvalidOperationException ex)
			{
				ULS.SendTraceTag(2208018u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Could not connect to system manager, probably not started yet. Exception: {0}\n{1}", ex.Message, ex.StackTrace);
			}
			Thread.Sleep(5000);
		}
		return manager.SearchApplication.GetSystemClient();
	}

	private void CleanExistingConfigs(string searchServiceApplicationName)
	{
		SharePointConfigurationPersistenceLayer sharePointConfigurationPersistenceLayer = new SharePointConfigurationPersistenceLayer(searchServiceApplicationName);
		sharePointConfigurationPersistenceLayer.CleanTables();
	}
}
