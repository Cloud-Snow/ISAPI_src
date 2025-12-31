using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.52.0")]
internal class DeletePersistToCacheBitMaskForRefLikePostDefinitionAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Delete PersistToCache bit mask from RefLike post definition attribute .";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.DeletePersistToCacheBitMaskForRefLikePostDefinition);
	}
}
