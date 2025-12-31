using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.118.0")]
internal class MakeSpsSipAddressPropertySearchable : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Sets the isSearchable bit for the SPS-SipAddress property.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.MakeSpsSipAddressPropertySearchable);
	}
}
