using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.111.0")]
internal class MoveToUpaSchema : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Move the database objects to UPA schema.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.MoveToUpaSchema);
		base.ProfileDatabase.UpaSchemaEnabled = true;
		base.ProfileDatabase.AudienceRulesNeedUpgrade = true;
		base.ProfileDatabase.Update();
	}
}
