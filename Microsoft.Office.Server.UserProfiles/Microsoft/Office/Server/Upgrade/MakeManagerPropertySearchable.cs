using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.103.0")]
internal class MakeManagerPropertySearchable : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Sets the isSearchable bit for the Manager property.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.MakeManagerPropertySearchable);
	}
}
