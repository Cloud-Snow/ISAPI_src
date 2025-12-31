using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.41.0")]
internal class BlogPostPrivacyProperty : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add a User Profile privacy property for the default value of Blog Post privacy setting.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.BlogPostPrivacyProperty);
	}
}
