using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.17.0")]
internal class RemoveReportChain_Temp : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Removes the ReportChain_Temp table.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RemoveReportChain_Temp);
	}
}
