using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.27.0")]
internal class UpgradeQueryTables : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Updating the schema for some query tables";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455579u, string.Format(CultureInfo.InvariantCulture, "Updating schema for MSSSearchAnalysisEngineConfiguration in database {0}", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.CreateMSSSearchAnalysisEngineConfiguration);
		base.Log.DebugTag(2455580u, string.Format(CultureInfo.InvariantCulture, "Updating schema for Rules-related tables in database {0}", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.CreateMSSRules);
	}
}
