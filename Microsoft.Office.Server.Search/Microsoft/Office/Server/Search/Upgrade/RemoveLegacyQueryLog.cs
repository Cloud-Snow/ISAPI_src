using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.72.0")]
internal class RemoveLegacyQueryLog : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Remove query logging legacy tables and columns from database";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455683u, string.Format(CultureInfo.InvariantCulture, "Remove query logging legacy tables and columns from database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.RemoveLegacyQueryLog);
	}
}
