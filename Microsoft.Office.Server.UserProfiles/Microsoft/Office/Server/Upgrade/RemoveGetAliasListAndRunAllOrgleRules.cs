using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.15.0")]
internal class RemoveGetAliasListAndRunAllOrgleRules : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Removes the stored procedure Profile_GetAliasList and Orgle_RunAllOrgleRules.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RemoveGetAliasListAndRunAllOrgleRules);
	}
}
