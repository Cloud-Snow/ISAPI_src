using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.22.0")]
internal class ProfilePropertiesUpgrader : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds new properties to the ProfileDB";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ProfilePropertiesUpgrader);
	}
}
