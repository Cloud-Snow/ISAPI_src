using System;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.DLC.Upgrade;

[TargetSchemaVersion("14.0.1.0")]
internal class DlcUpgradeConversionObjects : DlcPrejoinedFarmAction
{
	public override string Description => "Rename Document Conversions services.";

	public override void Upgrade()
	{
		base.Log.InfoTag(2467423u, "Started DLCUpgradeConversionObjects.Upgrade.");
		try
		{
			base.Log.DebugTag(2467424u, "Upgrading the Microsoft Launcher name");
			if (base.LauncherService != null)
			{
				base.LauncherService.Name = "DCLauncher16";
				base.LauncherService.Update();
				base.Log.DebugTag(2467425u, "Updated Launcher Service");
			}
			else
			{
				base.Log.DebugTag(2467426u, "No Launcher Service to update");
			}
			base.Log.DebugTag(2467427u, "Upgrading the Microsoft LoadBalancer name");
			if (base.LoadBalancerService != null)
			{
				base.LoadBalancerService.Name = "DCLoadBalancer16";
				base.LoadBalancerService.Update();
				base.Log.DebugTag(2467456u, "Updated LoadBalancer Service");
			}
			else
			{
				base.Log.DebugTag(2467457u, "No LoadBalancer Service to update");
			}
		}
		catch (Exception ex)
		{
			base.Log.DebugTag(2467458u, ex.ToString());
			throw;
		}
		finally
		{
			base.Log.DebugTag(2467459u, "Finished DlcUpgradeConversionObjects.Upgrade");
		}
	}
}
