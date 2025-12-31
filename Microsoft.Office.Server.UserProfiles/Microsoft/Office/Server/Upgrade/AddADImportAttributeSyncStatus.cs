using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.113.0")]
internal class AddADImportAttributeSyncStatus : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add attribute sync status column to enable tracking status on backfill of syncing attributes into UPA.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddADImportAttributeSyncStatus);
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.DefineObjectIdsType);
	}
}
