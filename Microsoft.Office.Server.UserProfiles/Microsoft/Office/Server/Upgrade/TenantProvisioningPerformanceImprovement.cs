using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.125.0")]
internal class TenantProvisioningPerformanceImprovement : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Improve the performance of tenant provisioning.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.TenantProvisioningPerformanceImprovement);
	}
}
