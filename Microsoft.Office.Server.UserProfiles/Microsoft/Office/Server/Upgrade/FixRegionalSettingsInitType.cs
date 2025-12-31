using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.68.0")]
internal class FixRegionalSettingsInitType : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Changes the data type of property SPS-RegionalSettings-Initialized to be bit instead of int on upgrade.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RegionalSettingsInitializedFix);
	}
}
