using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.5.0")]
internal sealed class UpdateMaxQueryTextLength : Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationAction
{
	public override void Upgrade()
	{
		SearchServiceApplication searchApplication = base.SearchApplication;
		base.Log.DebugTag(2474274u, "Upding max query text length for search service application '{0}'.", searchApplication.Name);
		searchApplication.MaxKeywordQueryTextLength = 4096;
		searchApplication.Update();
	}
}
