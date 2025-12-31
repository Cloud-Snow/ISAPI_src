using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.21.0")]
internal class CreateMicrofeedPostDefinitionTablesAndProcs : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Creates Microfeed Post Definition Table and updates oob microfeed post definitions.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.DropAndCreateMicrofeedPostDefinitions);
	}
}
