using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.3.0")]
internal class ReplaceEmptyGroupTitleStrings : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Replace any empty strings in UserMemberships.GroupTitle with nulls and make the column sparse.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ReplaceEmptyGroupTitleStrings);
	}
}
