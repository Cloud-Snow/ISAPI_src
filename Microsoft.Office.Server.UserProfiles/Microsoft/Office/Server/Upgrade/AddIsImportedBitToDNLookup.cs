using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.32.0")]
internal class AddIsImportedBitToDNLookup : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds the IsImported bit to DNLookup to help recovery full sync.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddIsImportedBitToDNLookup);
	}
}
