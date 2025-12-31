using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.174.0")]
internal class UpgradeMSSAnchorTextPrepStateLog : SPSearchDatabaseAction
{
	public override string Description => "UpgradeMSSAnchorTextPrepStateLog";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474447u, string.Format(CultureInfo.InvariantCulture, "UpgradeMSSAnchorTextPrepStateLog changes on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchGathererSqlScripts.UpgradeMSSAnchorTextPrepStateLog);
	}
}
