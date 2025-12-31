using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.78.0")]
internal class AddCanFollowUpToMicrofeedPostDefinitions : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Updates the MicrofeedPostDefinitions' PostAttributes to contain a value for CanFollowUp";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.DropAndCreateMicrofeedPostDefinitions);
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.CreateNewPostDefinitionsForO14ActivityEvents);
	}
}
