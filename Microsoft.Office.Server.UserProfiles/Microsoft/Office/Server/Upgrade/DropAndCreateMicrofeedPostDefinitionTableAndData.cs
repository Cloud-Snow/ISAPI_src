using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.28.0")]
internal class DropAndCreateMicrofeedPostDefinitionTableAndData : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Drop and creates microfeed post definition table with defualt definitions.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.DropAndCreateMicrofeedPostDefinitions);
	}
}
