using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.45.0")]
internal class LanguageAndRegionSectionMerge : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Remove SPS-Section-RegionalSettings to merge language and region settings, moving time zone between them. Also enable privacy override for language and regional settings";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.LanguageAndRegionSectionMerge);
	}
}
