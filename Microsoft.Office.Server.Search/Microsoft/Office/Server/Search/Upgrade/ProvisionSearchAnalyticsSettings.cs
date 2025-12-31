using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.127.0")]
internal class ProvisionSearchAnalyticsSettings : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Create search analytics settings";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455765u, string.Format(CultureInfo.InvariantCulture, "Create search analytics settings on database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.ProvisionSearchAnalyticsSettings);
	}
}
