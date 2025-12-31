using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.100.0")]
internal class PersonalSiteMonitoringEnhancementsInitialization : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add 4 new properties for monitoring personal site creation.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.PersonalSiteMonitoringEnhancementsInitialization);
	}
}
