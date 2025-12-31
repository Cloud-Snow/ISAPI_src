using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.47.0")]
internal class ImportDCMappiingSyncTimesUpgradeAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Update ADImportDCMapping table to add DCFilter, SyncSartTime and SyncEndTime columns.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ImportDCMappiingSyncTimesUpgrader);
	}
}
