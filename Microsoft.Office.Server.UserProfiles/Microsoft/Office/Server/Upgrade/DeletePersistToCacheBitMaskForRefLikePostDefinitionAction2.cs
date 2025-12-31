using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.81.0")]
internal class DeletePersistToCacheBitMaskForRefLikePostDefinitionAction2 : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Delete PersistToCache bit mask from RefLike post definition attribute again.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.DeletePersistToCacheBitMaskForRefLikePostDefinition);
	}
}
