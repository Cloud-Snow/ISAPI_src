using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

internal abstract class SearchServiceApplicationAction : SPAction
{
	protected Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationSequence SearchServiceApplicationSequence => base.SPSequence as Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationSequence;

	protected SearchServiceApplication SearchApplication => SearchServiceApplicationSequence.SearchApplication;

	public override void Rollback()
	{
	}

	public override void Commit()
	{
	}
}
