using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.20.0")]
internal class RegionalSettingsAndLanguageSettings : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adding new UserProfile properties to store user's regional and language settings.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RegionalSettingsAndLanguageSettings);
	}
}
