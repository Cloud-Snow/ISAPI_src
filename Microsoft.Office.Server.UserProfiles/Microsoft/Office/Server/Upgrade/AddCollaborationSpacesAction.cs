using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.101.0")]
internal class AddCollaborationSpacesAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add CollaborationSpaces table to the Profile DB schema.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddCollaborationSpaces);
	}
}
