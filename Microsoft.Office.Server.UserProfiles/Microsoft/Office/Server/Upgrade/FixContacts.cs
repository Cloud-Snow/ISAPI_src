using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.43.0")]
internal class FixContacts : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Create DNLookup entries for all DNContactLookup records.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.FixContacts);
	}
}
