using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.176.0")]
internal class ChangeIndexOnMSSCrawlUrlReport : SPSearchDatabaseAction
{
	public override string Description => "Change Index On MSSCrawlUrlReport";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474449u, string.Format(CultureInfo.InvariantCulture, "ChangeIndexOnMSSCrawlUrlReport upgrade on database '{0}'", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql("\r\n            IF EXISTS (SELECT * FROM sysindexes WHERE id = object_id(N'dbo.MSSCrawlUrlReport') AND name = N'IX_MSSCrawlUrlReport_DocID') \r\n            DROP INDEX dbo.MSSCrawlUrlReport.IX_MSSCrawlUrlReport_DocID\r\n            GO\r\n\r\n            IF NOT EXISTS (SELECT * FROM sysindexes WHERE id = object_id(N'dbo.MSSCrawlUrlReport') AND name = N'IX_MSSCrawlUrlReport_DocID') \r\n            CREATE NONCLUSTERED INDEX IX_MSSCrawlUrlReport_DocID ON dbo.MSSCrawlUrlReport (\r\n                [DocID], [IsDeleted]) INCLUDE ([HostID])\r\n                ON [PRIMARY]\r\n            GO\r\n            ");
	}
}
