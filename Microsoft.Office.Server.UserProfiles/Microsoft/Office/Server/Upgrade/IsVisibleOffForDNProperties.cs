using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.51.0")]
internal class IsVisibleOffForDNProperties : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Turn IsVisible off for properties that expose Distinguish Name (hence the Domain Controllers).";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.IsVisibleOffForDNProperties);
	}
}
