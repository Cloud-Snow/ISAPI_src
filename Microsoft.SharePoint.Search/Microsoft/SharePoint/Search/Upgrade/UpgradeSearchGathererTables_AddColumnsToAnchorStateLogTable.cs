using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.185.0")]
internal class UpgradeSearchGathererTables_AddColumnsToAnchorStateLogTable : SPSearchDatabaseAction
{
	public override string Description => "Upgrade Search Gatherer Tables: Add columns to MSSAnchorTextPrepStateLog table";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474458u, string.Format(CultureInfo.InvariantCulture, "UpgradeSearchGathererTables_AddColumnsToAnchorStateLogTable changes on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql("\r\n            IF NOT EXISTS (SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'MSSAnchorTextPrepStateLog' AND COLUMN_NAME = 'Duration')\r\n            ALTER TABLE dbo.MSSAnchorTextPrepStateLog ADD Duration int\r\n\r\n            IF NOT EXISTS (SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'MSSAnchorTextPrepStateLog' AND COLUMN_NAME = 'BatchSize')\r\n            ALTER TABLE dbo.MSSAnchorTextPrepStateLog ADD BatchSize int\r\n\r\n            IF NOT EXISTS (SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'MSSAnchorTextPrepStateLog' AND COLUMN_NAME = 'BatchID')\r\n            ALTER TABLE dbo.MSSAnchorTextPrepStateLog ADD BatchID uniqueidentifier \r\n\r\n            GO\r\n            ");
	}
}
