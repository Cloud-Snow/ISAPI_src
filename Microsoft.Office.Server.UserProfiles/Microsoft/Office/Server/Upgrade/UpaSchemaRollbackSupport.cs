using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.109.0")]
internal class UpaSchemaRollbackSupport : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Support the rollback of the UPA schema in Profile database.";

	public override void Upgrade()
	{
		base.ProfileDatabase.UpaSchemaEnabled = false;
		base.ProfileDatabase.AudienceRulesNeedUpgrade = true;
		base.ProfileDatabase.Update();
	}
}
