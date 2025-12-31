using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.121.0")]
internal class PulseMRUPeople : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add a property for storing Pulse MRU people list.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddPulseMRUPeople);
	}
}
