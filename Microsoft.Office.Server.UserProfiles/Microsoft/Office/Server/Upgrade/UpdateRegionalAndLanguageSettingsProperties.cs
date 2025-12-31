using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.24.0")]
internal class UpdateRegionalAndLanguageSettingsProperties : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Remove Collation property and update properties display order.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.UpdateRegionalAndLanguageSettingsProperties);
	}
}
