using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.120.0")]
internal class MakeMSOnlineObjectIDSearchable : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Sets the isSearchable bit for the msOnline-ObjectId property.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.MakeMSOnlineObjectIDSearchable);
	}
}
