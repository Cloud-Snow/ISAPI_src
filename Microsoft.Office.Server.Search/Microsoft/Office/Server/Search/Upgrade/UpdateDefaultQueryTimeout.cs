using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.6.0")]
internal sealed class UpdateDefaultQueryTimeout : Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationAction
{
	public override void Upgrade()
	{
		SearchServiceApplication searchApplication = base.SearchApplication;
		base.Log.DebugTag(2474275u, "Updating default query timeout to 15000 ms for search service application '{0}'.", searchApplication.Name);
		searchApplication.DefaultQueryTimeout = 15000;
		searchApplication.Update();
	}
}
