using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.18.0")]
internal class UpgradeBlockRankingAdminDB : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Adds block placement and clickpredict";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455561u, string.Format(CultureInfo.InvariantCulture, "Add block placement and clickpredict tables in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpgradeBlockRankingAdminDB);
	}
}
