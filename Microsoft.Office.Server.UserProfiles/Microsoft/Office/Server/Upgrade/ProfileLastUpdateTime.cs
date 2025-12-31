using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.89.0")]
internal class ProfileLastUpdateTime : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add SPS-ProfileLastUpdateTime to the Profile DB schema.";

	public override void Upgrade()
	{
	}
}
