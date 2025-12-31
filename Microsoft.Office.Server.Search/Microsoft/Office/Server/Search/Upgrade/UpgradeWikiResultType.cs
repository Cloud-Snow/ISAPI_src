using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.141.0")]
internal class UpgradeWikiResultType : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "UpgradeWikiResultType";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455777u, string.Format(CultureInfo.InvariantCulture, "UpgradeWikiResultType in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.GenerateScriptForOOBQueryRulesConfiguration());
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.ProvisionOOBResultTypes);
	}
}
