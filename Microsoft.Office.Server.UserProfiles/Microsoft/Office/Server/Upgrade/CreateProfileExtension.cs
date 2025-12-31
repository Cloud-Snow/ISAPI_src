using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("16.0.1.0")]
internal class CreateProfileExtension : Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionAction
{
	public override string Description => "provisions the UPA SQL schema in content database for the first time";

	public override void Upgrade()
	{
		SPContentDatabase database = (SPContentDatabase)base.UpgradableObject;
		ProfileDatabaseExtension.ProvisionSchema(database);
	}
}
