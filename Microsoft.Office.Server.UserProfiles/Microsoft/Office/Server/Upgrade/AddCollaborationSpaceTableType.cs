using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.102.0")]
internal class AddCollaborationSpaceTableType : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds tvpIdentifiers table type  to the Profile DB schema.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddCollaborationSpaceTableType);
	}
}
