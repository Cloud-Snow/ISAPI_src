using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.97.0")]
internal class AddSPSPicturePropertiesAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add SPS-PictureTimestamp, SPS-PicturePlaceholderState, and SPS-PictureExchangeSyncState to the Profile DB schema.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddSPSPictureProperties);
	}
}
