using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.48.0")]
internal class AddContentPushTablesAdminDb : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Add ContentPush Tables";

	public override void Upgrade()
	{
		base.Log.DebugTag(6604416u, string.Format(CultureInfo.InvariantCulture, "{0} in database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		ExecuteSql(Microsoft.Search.Upgrade.SearchSettingsSqlScripts.AddContentPushCertificatesTable);
		ExecuteSql(Microsoft.Search.Upgrade.SearchSettingsSqlScripts.AddContentPushTenantsTable);
	}
}
