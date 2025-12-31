using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.71.0")]
internal class RemovePushService_Admin : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Remove Push Service";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455682u, string.Format(CultureInfo.InvariantCulture, "RemovePushService_Admin on database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.RemovePushService_Admin);
	}
}
