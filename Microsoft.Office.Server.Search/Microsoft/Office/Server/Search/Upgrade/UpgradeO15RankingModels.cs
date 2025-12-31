using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.215.0")]
internal class UpgradeO15RankingModels : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Update the RankingModelXml for the O15 OOB default models";

	public override void Upgrade()
	{
		base.Log.DebugTag(2484102u, string.Format(CultureInfo.InvariantCulture, "UpgradeOrganicDefaultModel1 in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.RelevanceSqlScripts.O15RelevanceUpgrade2Script);
		ExecuteSql(Microsoft.Search.Upgrade.RelevanceSqlScripts.O15CatalogRelevanceUpgradeScript);
	}
}
