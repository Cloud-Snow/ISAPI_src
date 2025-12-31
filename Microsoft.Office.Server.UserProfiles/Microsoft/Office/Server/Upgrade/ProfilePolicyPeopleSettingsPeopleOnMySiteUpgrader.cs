using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.69.0")]
internal class ProfilePolicyPeopleSettingsPeopleOnMySiteUpgrader : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Move the 'People on My Site' property from the 'Privacy Settings' to the 'People Settings'";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ProfilePolicyPeopleSettingsPeopleOnMySiteUpgrader);
	}
}
