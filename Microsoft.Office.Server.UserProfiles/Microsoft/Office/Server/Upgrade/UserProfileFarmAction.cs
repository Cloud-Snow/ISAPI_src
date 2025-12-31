using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

internal abstract class UserProfileFarmAction : SPAction
{
	protected SPFarm Farm => base.UpgradableObject as SPFarm;

	public override void Rollback()
	{
	}

	public override void Commit()
	{
	}
}
