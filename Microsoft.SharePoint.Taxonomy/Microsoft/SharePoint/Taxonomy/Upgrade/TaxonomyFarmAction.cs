using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Taxonomy.Upgrade;

internal abstract class TaxonomyFarmAction : SPAction
{
	protected SPFarm Farm => base.UpgradableObject as SPFarm;

	public override void Rollback()
	{
	}

	public override void Commit()
	{
	}
}
