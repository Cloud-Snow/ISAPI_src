using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.54.0")]
internal class UpdateNewSeachTermSetsMapping : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Updates the new term set ids for SPS-JobTitle SPS-Location and Department.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.NewSeachTermSetsMappingUpgrader);
	}
}
