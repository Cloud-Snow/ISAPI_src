using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.72.0")]
internal class PartitionIDConstraintForBDCAndAllWebSyncTables : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds the foreign key constraint for BDC and AllWebsSync tables after first purging the invalid rows.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.PartitionIDConstraintForBDCAndAllWebSyncTables);
	}
}
