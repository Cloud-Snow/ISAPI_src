using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.11.0")]
internal class QueryRuleSchemaUpgrade : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Add tables/data for query rules.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.UpgradeScriptForFederationAndQueryRulesSchema);
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.CreateOOBOwner);
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.GetFederationOobDataProvisioningScriptForUpgrade(0));
	}
}
