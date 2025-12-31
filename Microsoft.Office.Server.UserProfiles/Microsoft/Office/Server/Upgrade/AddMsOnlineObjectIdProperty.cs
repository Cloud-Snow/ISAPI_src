using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.112.0")]
internal class AddMsOnlineObjectIdProperty : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds Add MsOnlineObjectId Property to the Profile DB.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddMsOnlineObjectIdProperty);
	}
}
