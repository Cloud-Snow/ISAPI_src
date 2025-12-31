using System;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.DLC.Upgrade;

[ActionBaseType(typeof(DlcPrejoinedFarmAction))]
[Guid("5CD504A3-AC00-482d-BFD0-E4297CF4B8C1")]
[TargetSchemaVersion("15.0.1.0")]
[TargetUpgradableObject(typeof(SPPrejoinedFarm))]
internal class DlcPrejoinedFarmSequence : SPPrejoinedFarmSequence
{
	private SPWindowsService m_launcher;

	private SPWindowsService m_loadBalancer;

	internal SPWindowsService LauncherService
	{
		get
		{
			if (m_launcher == null)
			{
				foreach (SPService service in base.Farm.Services)
				{
					if (service.Name.Equals("DCLauncher", StringComparison.OrdinalIgnoreCase))
					{
						m_launcher = service as SPWindowsService;
						if (m_launcher != null)
						{
							break;
						}
					}
				}
			}
			return m_launcher;
		}
	}

	internal SPWindowsService LoadBalancerService
	{
		get
		{
			if (m_loadBalancer == null)
			{
				foreach (SPService service in base.Farm.Services)
				{
					if (service.Name.Equals("DCLoadBalancer", StringComparison.OrdinalIgnoreCase))
					{
						m_loadBalancer = service as SPWindowsService;
						if (m_loadBalancer != null)
						{
							break;
						}
					}
				}
			}
			return m_loadBalancer;
		}
	}
}
