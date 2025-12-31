using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.21.0")]
internal class CleanupCBSAndMonitoringQueries : Microsoft.Office.Server.Search.Upgrade.SearchLinksDatabaseAction
{
	public override string Description => "Remove CBS and Minitoring queries from query logging";

	public override void Upgrade()
	{
		base.Log.DebugTag(2487583u, string.Format(CultureInfo.InvariantCulture, "Remove CBS and Minitoring queries from query logging in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchLinksSqlScripts.CleanupCBSAndMonitoringQueries);
	}
}
