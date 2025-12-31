using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

internal abstract class SPServerAction : SPAction
{
	protected SPSearchServiceInstance SearchServiceInstance => (base.SPSequence as SPServerSequence).SearchServiceInstance;

	public override void Commit()
	{
	}

	public override void Rollback()
	{
	}
}
