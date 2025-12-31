using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.116.0")]
internal class AddVideoPopupUserDialogSettings : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add profile properties to video portal popup user dialog.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddVideoPopupUserDialogSettings);
	}
}
