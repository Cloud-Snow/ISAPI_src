using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.85.0")]
internal class PersonalSiteInstantiationtateInitialization : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add SPS-PersonalSiteInstantiationState to the Profile DB schema.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.PersonalSiteInstantiationStateInitialization);
	}
}
