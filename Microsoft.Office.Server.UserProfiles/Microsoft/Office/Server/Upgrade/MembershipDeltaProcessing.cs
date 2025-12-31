using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.44.0")]
internal class MembershipDeltaProcessing : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds colums needed for membership delta processing.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.MembershipDeltaProcessing);
	}
}
