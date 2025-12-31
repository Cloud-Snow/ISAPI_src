using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.3.0")]
internal class AddTenantIDToMSSCrawlURLReportIndex : Microsoft.Office.Server.Search.Upgrade.SearchGathererDatabaseAction
{
	public override string Description => "Add 'TenantID' to the MSSCrawlURLReport index. Add a new TVF for the same.";

	public override void Upgrade()
	{
		base.Log.DebugTag(4575947u, string.Format(CultureInfo.InvariantCulture, "Create index for MSSCrawlURLReport with 'TenantID' in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchGathererSqlScripts.AddTenantIDToMSSCrawlURLReportIndex);
	}
}
