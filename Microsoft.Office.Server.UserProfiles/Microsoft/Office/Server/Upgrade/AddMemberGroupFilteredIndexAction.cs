using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.59.0")]
internal class AddMemberGroupFilteredIndexAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds new filtered index to MemberGroup table.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.FixUpCasingIssueInReportChainPK);
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddMemberGroupFilteredIndex);
	}
}
