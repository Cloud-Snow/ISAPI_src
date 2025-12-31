using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.40.0")]
internal class ImproveEnumProfileRecordsPerformance : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add two indexes to reduce the logical read cost of the module profile_EnumProfileRecords.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ImproveEnumProfileRecordsPerformance);
	}
}
