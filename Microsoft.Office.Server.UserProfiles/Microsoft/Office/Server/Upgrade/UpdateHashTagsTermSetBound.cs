using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.94.0")]
internal class UpdateHashTagsTermSetBound : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add SPS-HashTags to the Profile DB schema.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.UpdateHashTagsTermSetBound);
	}
}
