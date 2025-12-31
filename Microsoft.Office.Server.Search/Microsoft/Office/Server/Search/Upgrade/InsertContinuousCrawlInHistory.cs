using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.114.0")]
internal class InsertContinuousCrawlInHistory : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Insert Continuous Crawl Entry in the MssCrawlHistory table";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455752u, string.Format(CultureInfo.InvariantCulture, "Insert Continuous Crawl Entry in the MssCrawlHistory table on database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.InsertContinuousCrawlInHistory);
	}
}
