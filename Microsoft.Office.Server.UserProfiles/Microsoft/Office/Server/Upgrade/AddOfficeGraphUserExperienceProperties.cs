using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.108.0")]
internal class AddOfficeGraphUserExperienceProperties : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add profile properties to improve user experience in Office Graph.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddOfficeGraphUserExperiencePropertyUserType);
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddOfficeGraphUserExperiencePropertyHideFromAddressLists);
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddOfficeGraphUserExperiencePropertyRecipientTypeDetails);
	}
}
