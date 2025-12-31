using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.12.0")]
internal class UpgradeRichResultsTables : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Upgrades the Rich Results table schema";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455556u, string.Format(CultureInfo.InvariantCulture, "Upgrade Rich Results tables in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpgradeRichResultsTables);
	}
}
