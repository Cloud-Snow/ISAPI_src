using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.105.0")]
internal class AddOfficeGraphPrivacySettings : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add a property for privacy controls regarding Office Graph.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddOfficeGraphPrivacySettings);
	}
}
