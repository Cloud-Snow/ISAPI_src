using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Taxonomy.Upgrade;

internal abstract class TaxonomyServerAction : SPAction
{
	protected SPServer Server => base.UpgradableObject as SPServer;

	public override void Commit()
	{
	}

	public override void Rollback()
	{
	}
}
