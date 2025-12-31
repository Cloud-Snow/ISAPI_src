using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.91.0")]
internal class ProvisionQueryLogSettings : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Create query log settings";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455701u, string.Format(CultureInfo.InvariantCulture, "Create query log settings on database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.ProvisionQueryLogSettings);
	}
}
