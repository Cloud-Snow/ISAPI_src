using Microsoft.SharePoint;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

internal abstract class SiteAction : SPAction
{
	protected SPSite Site => base.UpgradableObject as SPSite;

	public override void Commit()
	{
	}

	public override void Rollback()
	{
	}
}
