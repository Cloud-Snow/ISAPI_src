using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class OsrvPrejoinedFarmAction : SPAction
{
	protected SPPrejoinedFarm PrejoinedFarm => base.UpgradableObject as SPPrejoinedFarm;

	protected SPFarm Farm => PrejoinedFarm.Farm;

	public override void Commit()
	{
	}

	public override void Rollback()
	{
	}

	protected OsrvPrejoinedFarmAction()
	{
	}
}
