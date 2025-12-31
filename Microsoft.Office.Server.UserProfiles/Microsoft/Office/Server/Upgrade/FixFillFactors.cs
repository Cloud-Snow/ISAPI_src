using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.16.0")]
internal class FixFillFactors : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Sets fill factors to reduce fragmentation and reduce I/O load.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.FixFillFactors);
	}
}
