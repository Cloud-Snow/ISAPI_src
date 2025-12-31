using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.42.0")]
internal class ReorganizeDNLookup : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Change the clustered index for DNLookup and other cleanup.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ReorganizeDNLookup);
	}
}
