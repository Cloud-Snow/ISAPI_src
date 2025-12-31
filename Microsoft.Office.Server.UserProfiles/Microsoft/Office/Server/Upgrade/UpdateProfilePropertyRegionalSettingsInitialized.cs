using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.29.0")]
internal class UpdateProfilePropertyRegionalSettingsInitialized : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Update SPS-RegionalSettings-Initialized privacy policy.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ProfilePropertyRegionalSettingsInitializedUpgrader);
	}
}
