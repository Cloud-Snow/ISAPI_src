using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.10.0")]
internal class LeadersTable : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Creates Leaders table.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.LeadersTable);
	}
}
