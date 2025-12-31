using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

internal abstract class SearchService2Action : SPAction
{
	protected SearchService SearchService => (base.SPSequence as Microsoft.Office.Server.Search.Upgrade.SearchServiceSequence2).SearchService;

	public override void Rollback()
	{
	}

	public override void Commit()
	{
	}
}
