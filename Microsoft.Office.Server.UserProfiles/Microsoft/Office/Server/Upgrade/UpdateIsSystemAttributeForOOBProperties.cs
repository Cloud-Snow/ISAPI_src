using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.92.0")]
internal class UpdateIsSystemAttributeForOOBProperties : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Update IsSystem attribute of several OOB properties to prevent deletion by admins.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.UpdateIsSystemAttributeForOOBProperties);
	}
}
