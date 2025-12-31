using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.76.0")]
internal class FilterOutUnlicensed : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Schema and Stored Procedures to Filter Out Unlicensed users for certain OUs in ADImport.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.FilterOutUnlicensed);
	}
}
