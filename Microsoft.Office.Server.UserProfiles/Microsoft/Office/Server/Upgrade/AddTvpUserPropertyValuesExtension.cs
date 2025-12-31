using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("16.0.4.0")]
internal class AddTvpUserPropertyValuesExtension : Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionAction
{
	public override string Description => "Add new table type tvpUserPropertyValues";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddtvpUserPropertyValues);
	}
}
