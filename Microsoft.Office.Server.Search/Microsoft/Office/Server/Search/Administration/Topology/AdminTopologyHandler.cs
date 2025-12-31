using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.ServiceModel;
using System.Threading;
using Microsoft.Ceres.CoreServices.Admin;
using Microsoft.Ceres.CoreServices.Services.SystemManager;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class AdminTopologyHandler : Microsoft.Office.Server.Search.Administration.Topology.CeresTopologyHandler
{
	public AdminTopologyHandler(Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager manager)
		: base(manager, typeof(AdminComponent))
	{
	}

	public override void Validate(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology)
	{
		base.Validate(previousTopology, newTopology);
		if (previousTopology == null || previousTopology.ComponentCount <= 0)
		{
			return;
		}
		IAdminServiceManagementAgent managementAgentClient = Manager.SystemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(Manager.SystemManager.NodeName, "AdminService");
		List<string> existingNodeNamesUpper = (from x in managementAgentClient.AllNodesInfo()
			select x.Name.ToUpperInvariant()).ToList();
		foreach (Component component in newTopology.Components)
		{
			while (HasComponentWithDuplicateName(previousTopology, newTopology, component, existingNodeNamesUpper))
			{
				string text = newTopology.GenerateNextComponentName(component.GetType());
				ULS.SendTraceTag(919564u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Found duplicate components for component {0} with possibly different deployment properties, renaming to {1}.", component, text);
				component.Name = text;
			}
		}
		Manager.Storage.StoreTopology(newTopology);
	}

	private static bool HasComponentWithDuplicateName(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology, Component component, List<string> existingNodeNamesUpper)
	{
		if (newTopology.Components.Count((Component x) => string.Equals(x.Name, component.Name, StringComparison.OrdinalIgnoreCase)) > 1)
		{
			return true;
		}
		if (previousTopology.Components.Any((Component x) => string.Equals(x.Name, component.Name, StringComparison.OrdinalIgnoreCase) && !x.EqualsDeployment(component)))
		{
			return true;
		}
		if (existingNodeNamesUpper.Contains(component.Name.ToUpperInvariant()) && !previousTopology.Components.Any((Component x) => string.Equals(x.Name, component.Name, StringComparison.OrdinalIgnoreCase)))
		{
			return true;
		}
		return false;
	}

	public override void AddNode(AbstractSystemClient systemManager, Component component)
	{
		IAdminServiceManagementAgent managementAgentClient = systemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(systemManager.NodeName, component.AdminAgentName);
		managementAgentClient.AddAdminNode(component.Name);
		ActivateUpdates();
	}

	public override void RemoveNode(AbstractSystemClient systemManager, Component component)
	{
		string name = component.Name;
		string adminAgentName = component.AdminAgentName;
		ULS.SendTraceTag(2221139u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Removing {0}", name);
		IAdminServiceManagementAgent managementAgentClient = systemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(systemManager.NodeName, adminAgentName);
		managementAgentClient.RemoveAdminNode(component.Name);
		ULS.SendTraceTag(2221140u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Removed {0} successfully.", name);
		ActivateUpdates();
	}

	public override bool RemoveComponent(Component component)
	{
		if (string.Equals(component.Name, Manager.SystemManager.NodeName, StringComparison.OrdinalIgnoreCase))
		{
			ActivateUpdates();
			ISystemManagerManagementAgent managementAgentClient = Manager.SystemManager.GetManagementAgentClient<ISystemManagerManagementAgent>(Manager.SystemManager.NodeName, "SystemManager");
			managementAgentClient.PrimaryCandidate = false;
			ULS.SendTraceTag(2412635u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Setting {0} to primaryCandidate=False and waiting for another admin component to take over as primary ", component.Name);
			if (managementAgentClient.Primary)
			{
				Stopwatch stopwatch = new Stopwatch();
				stopwatch.Start();
				bool flag = false;
				while (true)
				{
					try
					{
						while (true)
						{
							Thread.Sleep(5000);
							if (flag)
							{
								if (!Manager.Admin.Reconnect())
								{
									continue;
								}
								managementAgentClient = Manager.SystemManager.GetManagementAgentClient<ISystemManagerManagementAgent>(Manager.SystemManager.NodeName, "SystemManager");
								flag = false;
							}
							if (managementAgentClient.Primary && stopwatch.ElapsedMilliseconds <= 300000)
							{
								ULS.SendTraceTag(2221142u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, $"SystemManager {Manager.SystemManager.NodeName} is still primary, waiting until another admin to become primary.");
								continue;
							}
							break;
						}
					}
					catch (CommunicationException ex)
					{
						ULS.SendTraceTag(2221143u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Unable to determine whether SystemManager {0} is still primary, will retry after forcing reconnect. - {1}", Manager.SystemManager.NodeName, ex);
						flag = true;
						continue;
					}
					break;
				}
				if (managementAgentClient.Primary)
				{
					managementAgentClient.PrimaryCandidate = true;
					throw new InvalidTopologyOperationException("Unable to remove primary admin component [ " + component.Name + " ]. No other admin took over as primary within the allocated time.");
				}
				if (!Manager.Admin.Reconnect())
				{
					managementAgentClient.PrimaryCandidate = true;
					throw new SearchTopologyActivationException("Unable to connect to new system manager after switching to a new primary admin");
				}
			}
		}
		return base.RemoveComponent(component);
	}

	public override void ReadyComponents(IEnumerable<Component> components)
	{
		ActivateUpdates();
	}
}
