using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.23.0")]
internal class ChangeUserProfile_FullbDeletedIndex : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Replace the inefficient IX_UserProfile_bDeleted with a more efficient filtered index.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ChangeUserProfile_FullbDeletedIndex);
	}
}
