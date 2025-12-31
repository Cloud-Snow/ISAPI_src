using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.4.0")]
internal class QueryComponentCleanup : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Remove Query Components related tables";

	public override void Upgrade()
	{
		base.Log.DebugTag(4286110u, string.Format(CultureInfo.InvariantCulture, "Remove Query Components related tables in database {0}.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.QueryComponentCleanup);
	}
}
