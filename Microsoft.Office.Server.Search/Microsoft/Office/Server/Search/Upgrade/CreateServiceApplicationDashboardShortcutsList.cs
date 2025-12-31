using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("14.0.6.0")]
internal sealed class CreateServiceApplicationDashboardShortcutsList : Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationAction
{
	public override void Upgrade()
	{
		SearchServiceApplication searchApplication = base.SearchApplication;
		base.Log.DebugTag(2474271u, "Create shortcuts list if it doesn't exists for search services application '{0}'.", searchApplication.Name);
		searchApplication.CreateLinkListForApplication();
	}
}
