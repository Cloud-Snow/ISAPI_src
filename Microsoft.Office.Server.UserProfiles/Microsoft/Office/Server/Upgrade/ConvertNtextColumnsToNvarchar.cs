using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.26.0")]
internal class ConvertNtextColumnsToNvarchar : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Convert columns of type ntext into nvarchar.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ConvertNtextColumnsToNvarchar);
	}
}
