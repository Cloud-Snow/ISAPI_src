using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.127.0")]
internal class AddPointPublishingUrlProperty : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds the PointPublishingUrl property to the Profile DB.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddPointPublishingUrlProperty);
	}
}
