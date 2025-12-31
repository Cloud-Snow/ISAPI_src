using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.114.0")]
internal class AddActivityFeedIndexes : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add indexes to ActivityEventsPublished and ActivityEventsConsolidated tables.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddActivityFeedIndexes);
	}
}
