using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

internal abstract class SearchServiceAction : SPAction
{
	protected SearchService SearchService => (base.SPSequence as Microsoft.Office.Server.Search.Upgrade.SearchServiceSequence).SearchService;

	public override void Rollback()
	{
	}

	public override void Commit()
	{
	}
}
