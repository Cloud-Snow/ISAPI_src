using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.150.0")]
internal class AddSiteSuggestionRankingModel : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "AddSiteSuggestionRankingModel";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457606u, string.Format(CultureInfo.InvariantCulture, "AddSiteSuggestionRankingModel in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.RelevanceSqlScripts.SiteSuggestionRelevanceUpgradeScript);
	}
}
