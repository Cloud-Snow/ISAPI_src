using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("16.0.5.0")]
internal class AddTenantInstanceIdProperty2 : Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionAction
{
	public override string Description => "Add TenantInstanceId property to profile DB.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddTenantInstanceIdProperty);
	}
}
