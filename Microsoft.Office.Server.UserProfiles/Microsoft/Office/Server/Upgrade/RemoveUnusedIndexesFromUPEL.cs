using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.6.0")]
internal class RemoveUnusedIndexesFromUPEL : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Remove two unused indexes from the UserProfileEventLog.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RemoveUnusedIndexesFromUPEL);
	}
}
