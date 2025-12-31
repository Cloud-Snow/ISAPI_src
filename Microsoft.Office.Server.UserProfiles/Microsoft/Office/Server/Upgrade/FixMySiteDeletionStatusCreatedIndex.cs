using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.73.0")]
internal class FixMySiteDeletionStatusCreatedIndex : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add a missing partition column to IX_MySiteDeletionStatus_Created.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.FixMySiteDeletionStatusCreatedIndex);
	}
}
