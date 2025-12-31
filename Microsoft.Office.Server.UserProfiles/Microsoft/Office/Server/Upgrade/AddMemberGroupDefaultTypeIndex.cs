using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.13.0")]
internal class AddMemberGroupDefaultTypeIndex : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add a filtered index to MemberGroup for the default type.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddMemberGroupDefaultTypeIndex);
	}
}
