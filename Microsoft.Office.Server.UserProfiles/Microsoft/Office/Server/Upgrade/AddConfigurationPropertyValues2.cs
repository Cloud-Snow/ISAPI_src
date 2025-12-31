using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("16.0.3.0")]
internal class AddConfigurationPropertyValues2 : Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionAction
{
	public override string Description => "NO-OP - Should not be created in the Content DB";

	public override void Upgrade()
	{
	}
}
