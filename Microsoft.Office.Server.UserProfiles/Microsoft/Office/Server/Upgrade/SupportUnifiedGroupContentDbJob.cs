using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.126.0")]
internal class SupportUnifiedGroupContentDbJob : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "UnifiedGroupContentDbJob";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.UnifiedGroupContentDbJob);
	}
}
