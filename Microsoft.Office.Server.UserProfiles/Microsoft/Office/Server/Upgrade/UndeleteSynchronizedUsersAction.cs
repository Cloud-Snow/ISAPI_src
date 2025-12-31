using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.48.0")]
internal class UndeleteSynchronizedUsersAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Undelete the users that are synchronized but marked for deletion.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.UndeleteSynchronizedUsers);
	}
}
