using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.184.0")]
internal class UpgradeSearchGathererTables_FixAnchorTextFromIndex : SPSearchDatabaseAction
{
	public override string Description => "Upgrade Search Gatherer Tables: Modify IX_AnchorTextFrom index";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474457u, string.Format(CultureInfo.InvariantCulture, "UpgradeSearchGathererTables_FixAnchorTextFromIndex changes on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql("\r\n            IF EXISTS (SELECT * FROM sysindexes WHERE id = object_id(N'dbo.' + N'MSSAnchorText') AND name = N'IX_AnchorTextFrom') \r\n            BEGIN\r\n                DROP INDEX dbo.MSSAnchorText.IX_AnchorTextFrom\r\n            END\r\n            GO\r\n\r\n            CREATE CLUSTERED INDEX [IX_AnchorTextFrom] ON [dbo].[MSSAnchorText] \r\n            (\r\n                [SourceDocID] ASC,\r\n\t        [TargetDocID] ASC,\r\n\t        [LinkID] ASC\r\n            ) ON [PRIMARY]\r\n            GO\r\n            ");
	}
}
