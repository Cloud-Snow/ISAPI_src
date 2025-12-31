using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.36.0")]
internal class ProfilePrivacyProperties : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add User Profile privacy properties and policies for their default values";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ProfilePrivacyProperties);
	}
}
