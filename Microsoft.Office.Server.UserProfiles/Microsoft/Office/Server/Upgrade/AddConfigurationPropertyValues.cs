using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("16.0.3.0")]
internal class AddConfigurationPropertyValues : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add ConfigPropertyValues table.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddConfigPropertyValues);
	}
}
