using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.ServiceModel;
using System.Threading;
using Microsoft.Ceres.CoreServices.Admin;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.CoreServices.Utils.Async;
using Microsoft.Ceres.HostController.WcfTypes;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class CeresTopologyHandler : Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler
{
	public const string BasicAdminAgentName = "AdminService";

	protected Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager Manager;

	private readonly Type componentType;

	public Type ComponentType => componentType;

	protected CeresTopologyHandler(Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager, Type componentType)
	{
		this.componentType = componentType;
		Manager = manager;
	}

	public virtual void Validate(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology)
	{
		if (!newTopology.Components.Any((Component x) => x.GetType() == componentType))
		{
			throw new InvalidTopologyException("Topology does not contain any components of type " + componentType);
		}
	}

	public virtual bool AddComponent(Component component)
	{
		ULS.SendTraceTag(2412636u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Adding component '{0}'", component.Name);
		AbstractSystemClient systemManager = Manager.SystemManager;
		if (!Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer.IsHostControllerRunningOnServer(component.ServerName))
		{
			throw new SearchTopologyActivationException("Could not connect to HostController on server" + component.ServerName);
		}
		bool flag = Manager.Admin.IsComponentAdded(component);
		bool flag2 = !Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.GetConstellationNodeNames(Manager).Contains(component.Name, StringComparer.OrdinalIgnoreCase);
		if (flag2)
		{
			if (flag)
			{
				ULS.SendTraceTag(2412638u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Orphan node detected : '{0}' in Server {1}", component.Name, component.ServerName);
				throw new SearchTopologyActivationException("Orphan node " + component.Name + " found in server " + component.ServerName);
			}
			ULS.SendTraceTag(2412637u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Adding to [Admin Service] node : '{0}' ", component.Name);
			AddNode(systemManager, component);
		}
		if (!flag)
		{
			IAdminServiceManagementAgent managementAgentClient = systemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(systemManager.NodeName, "AdminService");
			string uriString = $"net.tcp://{component.ServerName}/ceres/hostcontroller/nettcp";
			uriString = managementAgentClient.AddHost(new Uri(uriString));
			managementAgentClient.AddNodeMapping(component.Name, uriString);
			ULS.SendTraceTag(2412639u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Adding to [HostController] node : '{0}' ", component.Name);
			Manager.Admin.StartComponent(component);
		}
		return flag2;
	}

	public virtual void AddNode(AbstractSystemClient systemManager, Component component)
	{
		PollingForAdminBusy(systemManager);
		INodeOperationsManagementAgent managementAgentClient = systemManager.GetManagementAgentClient<INodeOperationsManagementAgent>(systemManager.NodeName, component.AdminAgentName);
		managementAgentClient.AddNamedNode(component.Name);
	}

	public virtual bool RemoveComponent(Component component)
	{
		ULS.SendTraceTag(2412640u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Removing component '{0}'", component.Name);
		AbstractSystemClient systemManager = Manager.SystemManager;
		IAdminServiceManagementAgent managementAgentClient = systemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(systemManager.NodeName, "AdminService");
		List<string> source = (from x in managementAgentClient.AllNodesInfo()
			select x.Name.ToUpperInvariant()).ToList();
		bool flag = source.Contains(component.Name, StringComparer.OrdinalIgnoreCase);
		if (flag)
		{
			ULS.SendTraceTag(2412641u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Removing from [Admin Service] node : '{0}'", component.Name);
			RemoveNode(systemManager, component);
		}
		try
		{
			if (Manager.Admin.IsComponentAdded(component))
			{
				ULS.SendTraceTag(2412642u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Removing from [HostController] node  : '{0}'", component.Name);
				StopWaitKillComponent(component);
				Manager.Admin.GetHostController(component).RemoveNode(Manager.SystemName, component.Name);
			}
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
			ULS.SendTraceTag(2412643u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Could not remove from [HostController] node : '{0}'. Exception {1}", component, ex3);
		}
		return flag;
	}

	public virtual void RemoveNode(AbstractSystemClient systemManager, Component component)
	{
		PollingForAdminBusy(systemManager);
		INodeOperationsManagementAgent managementAgentClient = systemManager.GetManagementAgentClient<INodeOperationsManagementAgent>(systemManager.NodeName, component.AdminAgentName);
		managementAgentClient.RemoveNode(component.Name);
	}

	public virtual IEnumerable<Component> GetComponents()
	{
		return null;
	}

	public virtual void ReadyComponents(IEnumerable<Component> components)
	{
	}

	public virtual void RedistributeData(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology)
	{
	}

	public virtual void ActivateTopology(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology)
	{
	}

	private void StopWaitKillComponent(Component component)
	{
		if (Manager.Admin.IsComponentStopped(component))
		{
			return;
		}
		IHostController hostController = Manager.Admin.GetHostController(component);
		try
		{
			hostController.ShutdownNode(Manager.SystemName, component.Name);
		}
		catch (Exception)
		{
			ULS.SendTraceTag(919574u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Failure to stop component {0}, waiting for it to stop on its own", component.Name);
		}
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		while (!Manager.Admin.IsComponentStopped(component) && stopwatch.ElapsedMilliseconds <= 300000)
		{
			Thread.Sleep(5000);
		}
		if (Manager.Admin.IsComponentStopped(component))
		{
			return;
		}
		try
		{
			hostController.KillNode(Manager.SystemName, component.Name);
		}
		catch (Exception)
		{
			ULS.SendTraceTag(919575u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Failure to kill component {0}, trying to remove.", component.Name);
		}
	}

	protected virtual void ActivateUpdates()
	{
		ULS.SendTraceTag(919576u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Activating updates...");
		UpdateConfiguration();
		Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer.WaitForAdminComponents(Manager.SystemManager);
		ULS.SendTraceTag(919578u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Activating updates completed successfully");
	}

	private void UpdateConfiguration()
	{
		ULS.SendTraceTag(2221144u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Updating configurations.");
		try
		{
			PollingForAdminBusy(Manager.SystemManager);
			IAdminServiceManagementAgent managementAgentClient = Manager.SystemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(Manager.SystemManager.NodeName, "AdminService");
			AsyncHandle handle = managementAgentClient.StartUpdateConfiguration();
			bool status;
			while (!managementAgentClient.PollUpdateConfiguration(handle, out status))
			{
				ULS.SendTraceTag(5330646u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Waiting for system manager to start applying constellation.");
				Thread.Sleep(20000);
			}
			while (managementAgentClient.IsPendingReconfiguration)
			{
				ULS.SendTraceTag(2221149u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Waiting until pending configurations to finish.");
				Thread.Sleep(20000);
			}
		}
		catch (CommunicationException ex)
		{
			ULS.SendTraceTag(2221146u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Failed to Update configuration. {0}", ex);
			throw;
		}
		ULS.SendTraceTag(2221145u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Configurations updated.");
		LogAdminServiceAndConstellationNodes();
	}

	protected Microsoft.Ceres.CoreServices.Admin.NodeInfo GetNodeInformation(Component component)
	{
		IAdminServiceManagementAgent managementAgentClient = Manager.SystemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(Manager.SystemManager.NodeName, "AdminService");
		return managementAgentClient.NodeInfo(component.Name);
	}

	private void LogAdminServiceAndConstellationNodes()
	{
		IEnumerable<string> constellationNodeNames = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.GetConstellationNodeNames(Manager);
		ULS.SendTraceTag(2412672u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, string.Format("[ Constellation ] Nodes : {0}", string.Join(", ", constellationNodeNames)));
		AbstractSystemClient systemManager = Manager.SystemManager;
		IAdminServiceManagementAgent managementAgentClient = systemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(systemManager.NodeName, "AdminService");
		List<string> values = (from x in managementAgentClient.AllNodesInfo()
			select x.Name.ToUpperInvariant()).ToList();
		ULS.SendTraceTag(2412673u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, string.Format("[ Admin Service ] Nodes : {0}", string.Join(", ", values)));
	}

	private void PollingForAdminBusy(AbstractSystemClient systemManager)
	{
		IAdminServiceManagementAgent managementAgentClient = systemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(Manager.SystemManager.NodeName, "AdminService");
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		while (managementAgentClient.IsPendingReconfiguration)
		{
			if (stopwatch.ElapsedMilliseconds > 300000)
			{
				ULS.SendTraceTag(2454789u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Polling for BasicAdmin busy has timed out.");
				break;
			}
			ULS.SendTraceTag(2454790u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "BasicAdmin is busy. IsPendingReconfiguration returned true. Will re-try again.");
			Thread.Sleep(60000);
		}
	}
}
