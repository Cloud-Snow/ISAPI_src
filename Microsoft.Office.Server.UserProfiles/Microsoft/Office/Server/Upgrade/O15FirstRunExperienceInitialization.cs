using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.84.0")]
internal class O15FirstRunExperienceInitialization : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add SPS-O15FirstRunExperience to the Profile DB schema.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.O15FirstRunExperienceInitialization);
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddO15DefaultFirstRunProfileValue);
	}
}
