using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.56.0")]
internal class AddMissingObjectIDPropertyValueAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds missing ObjectID entries in UserProfileValue table.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddMissingObjectIDPropertyValue);
	}
}
