using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.2.0")]
internal class ChangeUserMembershipsClusteringKey : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Change the clustering key of the UserMemberships table to be much smaller and to be monotonic.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ChangeUserMembershipsClusteringKey);
	}
}
