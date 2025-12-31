using System;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.DLC.Upgrade;

internal abstract class PolicyConfigServiceAction : DlcFarmAction
{
	protected abstract string UpgradeActionName { get; }

	public override void Upgrade()
	{
		base.Log.InfoTag(2467483u, "ENTER -- {0}::Upgrade()", UpgradeActionName);
		PolicyConfigService value = SPFarm.Local.Services.GetValue<PolicyConfigService>(PolicyConfigService.ServiceName);
		if (value != null)
		{
			try
			{
				UpgradePolicyConfigService(value);
			}
			catch (Exception ex)
			{
				base.Log.ErrorTag(2467484u, "Failed to run {0}::Upgrade. Error:\n\n{1}", UpgradeActionName, ex.ToString());
				throw;
			}
			base.Log.InfoTag(2467485u, "LEAVE -- {0}::Upgrade()", UpgradeActionName);
		}
		else
		{
			base.Log.WarningTag(2467486u, "Skipping upgrade action {0} because the PolicyConfigService was not found.", UpgradeActionName);
		}
		base.Log.InfoTag(2467487u, "LEAVE -- {0}::Upgrade()", UpgradeActionName);
	}

	protected abstract void UpgradePolicyConfigService(PolicyConfigService service);
}
