using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.1.0")]
internal class RemoveUserProfileFullDocID : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Removes the unused column UserProfile_Full.DocId.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RemoveUserProfileFullDocID);
	}
}
