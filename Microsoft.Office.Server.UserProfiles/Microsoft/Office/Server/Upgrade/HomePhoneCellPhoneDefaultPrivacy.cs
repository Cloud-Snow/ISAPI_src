using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.88.0")]
internal class HomePhoneCellPhoneDefaultPrivacy : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Update default privacy of HomePhone and CellPhone properties to Everyone.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.HomePhoneCellPhoneDefaultPrivacy);
	}
}
