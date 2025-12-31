using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.5.0")]
internal class RemoveProfileStatsHandleDeletes : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Removes the unused column Profile_Stats.bHandleDeletes.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RemoveProfileStatsHandleDeletes);
	}
}
