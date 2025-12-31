using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.30.0")]
internal class ProfileDBSearchTermStats : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Removes instanceCount from search term indexes.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ProfileDBSearchTermStats);
	}
}
