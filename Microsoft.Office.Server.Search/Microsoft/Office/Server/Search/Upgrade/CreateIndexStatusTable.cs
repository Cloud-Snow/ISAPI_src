using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.81.0")]
internal class CreateIndexStatusTable : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Create MSSIndexStatusChange table and add the entry.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455692u, string.Format(CultureInfo.InvariantCulture, "CreateIndexStatusTable in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.CreateMSSIndexStatusChange);
	}
}
