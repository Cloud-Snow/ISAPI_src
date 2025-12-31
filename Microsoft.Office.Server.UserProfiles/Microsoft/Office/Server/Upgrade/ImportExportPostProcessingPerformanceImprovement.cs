using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.124.0")]
internal class ImportExportPostProcessingPerformanceImprovement : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Improve the performance of Import/Export post-processing.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ImportExportPostProcessingPerformanceImprovement);
	}
}
