using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.46.0")]
internal class UpdateSyncCookieSizeForADImportDCMappingUpgradeAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Update SyncCookie column to max binary size.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.UpdateSyncCookieSizeForADImportDCMappingUpgradeAction);
	}
}
