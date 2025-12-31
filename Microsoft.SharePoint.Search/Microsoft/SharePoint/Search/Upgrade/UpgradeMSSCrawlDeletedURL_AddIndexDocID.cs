using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.191.0")]
internal class UpgradeMSSCrawlDeletedURL_AddIndexDocID : SPSearchDatabaseAction
{
	public override string Description => "Upgrade MSSCrawlDeletedURL Add Index on DocID";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474464u, string.Format(CultureInfo.InvariantCulture, "UpgradeMSSCrawlDeletedURL_AddIndexDocID upgrade on database '{0}'", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql("\r\n            IF NOT EXISTS (SELECT * FROM sysindexes WHERE id = object_id(N'dbo.' + N'MSSCrawlDeletedURL') AND name = N'IX_MSSCrawlDeletedURL_DocID') \r\n            CREATE NONCLUSTERED INDEX IX_MSSCrawlDeletedURL_DocID ON dbo.MSSCrawlDeletedURL([DocID]) ON [PRIMARY]\r\n            GO\r\n            ");
	}
}
