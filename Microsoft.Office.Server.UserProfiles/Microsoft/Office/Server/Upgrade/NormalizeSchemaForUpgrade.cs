using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.58.0")]
internal class NormalizeSchemaForUpgrade : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Normalize schema to bring upgraded DB in sync with a brand new DB schema.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.NormalizeSchemaForUpgrade);
	}
}
