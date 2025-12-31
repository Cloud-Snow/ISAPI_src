using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.79.0")]
internal class CreateEventLogIndexAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds an index to event log to help WSS sync job.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.CreateEventLogIndex);
	}
}
