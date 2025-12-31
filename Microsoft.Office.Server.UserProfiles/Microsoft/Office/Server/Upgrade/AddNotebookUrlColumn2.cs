using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("16.0.2.0")]
internal class AddNotebookUrlColumn2 : Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionAction
{
	public override string Description => "Add NotebookUrl column to Unified Groups schema.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddNotebookUrlToUnifiedGroups);
	}
}
