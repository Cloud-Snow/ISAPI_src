using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.93.0")]
internal class RemoveProfileLastUpdateTime : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Remove SPS-ProfileLastUpdateTime from the Profile DB schema.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RemoveProfileLastUpdateTime);
	}
}
