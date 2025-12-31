using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.50.0")]
internal class MoveRegionalPropertyDisplayOrder : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Moves the display order range of Regional Properties to take the range 5450-5466.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.MoveRegionalPropertyDisplayOrder);
	}
}
