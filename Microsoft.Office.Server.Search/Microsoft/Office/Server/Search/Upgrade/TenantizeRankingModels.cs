using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.21.0")]
internal class TenantizeRankingModels : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Upgrade action TenantizeRankingModels";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455564u, string.Format(CultureInfo.InvariantCulture, "Executing upgrade script TenantizeRankingModels on database {0}", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.TenantizeRankingModels);
		base.Log.DebugTag(2455565u, "Finished executing upgrade script TenantizeRankingModels.");
	}
}
