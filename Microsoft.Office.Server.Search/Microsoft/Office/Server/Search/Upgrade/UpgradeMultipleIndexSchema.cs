using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.9.0")]
internal class UpgradeMultipleIndexSchema : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Upgrade schema tables for tenant and sitecollection specific schemas";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455554u, string.Format(CultureInfo.InvariantCulture, "Upgrading schema tables for multiple index schemas on database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpgradeSchemaTablesMultipleSchemas);
	}
}
