using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.14.0")]
internal class RemoveUserMembershipsExpandedRows : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Removes the expanded memberships and the associated column IsExpanded from UserMemberships.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RemoveUserMembershipsExpandedRows);
	}
}
