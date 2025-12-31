using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.33.0")]
internal class ADImportTimeDiagnostics : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add WhenImported to DNLookup, and WhenRetried to ADImportFailedItems for diagnostics.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ADImportTimeDiagnostics);
	}
}
