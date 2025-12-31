using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.13.0")]
internal class QuerySuggestionsAndStatistics : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Provision query suggestions and statistics tables";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455557u, string.Format(CultureInfo.InvariantCulture, "Provision query suggestions and statistics in Admin DB '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.ProvisionQuerySuggestionsAndStatistics);
	}
}
