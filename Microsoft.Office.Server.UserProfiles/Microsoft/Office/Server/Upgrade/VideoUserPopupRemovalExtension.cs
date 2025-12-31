using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("16.0.9.0")]
internal class VideoUserPopupRemovalExtension : Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionAction
{
	public override string Description => "Remove VideoUserPopup (6106) property from relevant tables";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.VideoUserPopupRemovalScript);
	}
}
