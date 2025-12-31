using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.66.0")]
internal class AddInternalReferencePostFeedDefintion : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Drop and creates microfeed post definition table with default definitions.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.CreateNewPostDefinitionsForO14ActivityEvents);
	}
}
