using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.93.0")]
internal class RankerTuningTablesOwnership : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Handle Ownership consistently for Ranker Tuning tables";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455703u, string.Format(CultureInfo.InvariantCulture, "Handle Ownership consistently for Ranker Tuning in Admin DB '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.SchemaUpgradeForRankerTuning2);
	}
}
