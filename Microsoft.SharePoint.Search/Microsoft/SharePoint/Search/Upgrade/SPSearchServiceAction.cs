using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

internal abstract class SPSearchServiceAction : SPAction
{
	protected SPSearchService SearchService => (base.SPSequence as SPSearchServiceSequence2).SearchService;

	public override void Rollback()
	{
	}

	public override void Commit()
	{
	}
}
