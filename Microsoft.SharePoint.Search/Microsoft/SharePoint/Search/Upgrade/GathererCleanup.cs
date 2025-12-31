using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.193.0")]
internal class GathererCleanup : SPSearchDatabaseAction
{
	public override string Description => "Gatherer Cleanup";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474466u, string.Format(CultureInfo.InvariantCulture, "GathererCleanup upgrade on database '{0}'", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchGathererSqlScripts.GathererCleanup + " \r\n            IF  EXISTS (SELECT * FROM sys.indexes WHERE object_id = OBJECT_ID(N'[dbo].[MSSTranTempTable0]') AND name = N'IX_MSSTranTempTable0_LinkID')\r\n            BEGIN\r\n                DROP INDEX [IX_MSSTranTempTable0_LinkID] ON [dbo].[MSSTranTempTable0]\r\n            END\r\n\r\n            IF EXISTS (SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'MSSTranTempTable0' AND COLUMN_NAME = 'LinkID')\r\n            BEGIN\r\n                ALTER TABLE [dbo].[MSSTranTempTable0] DROP COLUMN [LinkID]\r\n            END\r\n\r\n            ALTER TABLE [dbo].[MSSTranTempTable0] ADD [LinkID] bigint IDENTITY(1,1)\r\n            CREATE UNIQUE CLUSTERED INDEX [IX_MSSTranTempTable0_LinkID] ON [dbo].[MSSTranTempTable0] ([LinkID]) ON [PRIMARY]\r\n            GO\r\n\r\n            ");
	}
}
