using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.30.0")]
internal class UpgradeDefinitionAggregationProperties : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Upgrade Property Schema for Definition Aggregation Properties";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455584u, string.Format(CultureInfo.InvariantCulture, "Executing upgrade script UpgradeDefinitionAggregationProperties on database {0}", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpgradeDefinitionAggregationProperties);
		base.Log.DebugTag(2455585u, "Finished executing upgrade script UpgradeDefinitionAggregationProperties.");
	}
}
