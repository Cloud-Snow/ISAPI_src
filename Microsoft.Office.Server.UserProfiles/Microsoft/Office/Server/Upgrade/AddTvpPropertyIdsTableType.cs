using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.123.0")]
internal class AddTvpPropertyIdsTableType : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add tvpPropertyIds table type.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddPropertyIdsTableType);
	}
}
