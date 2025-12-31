using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.49.0")]
internal class ImportDCMappingDCUseSSLUpgradeAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Update ADImportDCMapping table to add DSUseSSL.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ImportDCMappingSSLAndFilterUpgrader);
	}
}
