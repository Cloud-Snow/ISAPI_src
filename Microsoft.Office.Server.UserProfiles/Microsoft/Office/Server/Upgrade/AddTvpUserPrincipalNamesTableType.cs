using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.117.0")]
internal class AddTvpUserPrincipalNamesTableType : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add tvpUserPrincipalNames table type.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddUpnsTableType);
	}
}
