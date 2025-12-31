using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.4.0")]
internal sealed class EnsureCustomDictionaryDeploymentTimerJob : Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationAction
{
	public override void Upgrade()
	{
		SearchServiceApplication searchApplication = base.SearchApplication;
		base.Log.DebugTag(2474273u, "Registering Custom Dictionary Update Timer JobDefinition for search services application '{0}'.", searchApplication.Name);
		Microsoft.Office.Server.Search.Administration.CustomDictionaryDeploymentJobDefinition.EnsureJob(searchApplication);
	}
}
