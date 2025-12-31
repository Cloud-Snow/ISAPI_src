using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.55.0")]
internal class PersonalSiteCapabilitiesInitialization : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add SPS-PersonalSiteCapabilities to the Profile DB schema.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.PersonalSiteCapabilitiesInitialization);
	}
}
