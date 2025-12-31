using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.168.0")]
internal class UpgradeQueryRulesConditions2 : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Update query rule conditions for all file types";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457624u, string.Format(CultureInfo.InvariantCulture, "UpgradeQueryRulesConditions2 in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.GenerateScriptForOOBQueryRulesConfiguration());
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.GetConversationsOobDataProvisioningScript());
	}
}
