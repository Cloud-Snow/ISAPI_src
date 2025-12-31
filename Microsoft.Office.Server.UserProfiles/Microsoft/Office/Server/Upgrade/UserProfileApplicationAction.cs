using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

internal abstract class UserProfileApplicationAction : SPAction
{
	protected Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication => base.UpgradableObject as Microsoft.Office.Server.Administration.UserProfileApplication;

	public override void Rollback()
	{
	}

	public override void Commit()
	{
	}
}
