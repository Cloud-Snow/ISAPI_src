using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.57.0")]
internal class AddNoMembershipRecursiveSelfParentsCheck : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add a check to MembershipRecursive that no groups are parents of themselves.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddNoMembershipRecursiveSelfParentsCheck);
	}
}
