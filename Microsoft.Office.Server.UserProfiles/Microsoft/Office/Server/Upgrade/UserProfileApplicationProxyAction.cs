using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

internal abstract class UserProfileApplicationProxyAction : SPAction
{
	protected Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy => base.UpgradableObject as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;

	public override void Rollback()
	{
	}

	public override void Commit()
	{
	}
}
