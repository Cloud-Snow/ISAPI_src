using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.18.0")]
internal class ImproveADImportPerformance : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Improve AD import performance.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ImproveADImportPerformance);
	}
}
