using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.179.0")]
internal class UpgradeMSSCrawlComponentsStateLog_AddClusteredIndex : SPSearchDatabaseAction
{
	public override string Description => "Upgrade MSSCrawlComponentsStateLog Add Clustered Index";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474452u, string.Format(CultureInfo.InvariantCulture, "UpgradeMSSCrawlComponentsStateLog_AddClusteredIndex upgrade on database '{0}'", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql("\r\n            IF NOT EXISTS (SELECT * FROM sysindexes WHERE id = object_id(N'dbo.' + N'MSSCrawlComponentsStateLog') AND name = N'IX_MSSCrawlComponentsStateLog_Cluster')\r\n            CREATE CLUSTERED INDEX IX_MSSCrawlComponentsStateLog_Cluster ON dbo.MSSCrawlComponentsStateLog([CrawlID]) ON [PRIMARY]\r\n            GO");
	}
}
