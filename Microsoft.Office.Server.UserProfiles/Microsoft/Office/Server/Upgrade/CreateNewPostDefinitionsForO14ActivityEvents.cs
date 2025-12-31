using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.38.0")]
internal class CreateNewPostDefinitionsForO14ActivityEvents : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add new post definitions for replacing O14 activity events.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.CreateNewPostDefinitionsForO14ActivityEvents);
	}
}
