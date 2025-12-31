using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.72.0")]
internal class AddTenantMoveTargetEndpointsTableAdminDb : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Add Tenant Move Target Endpoints Table";

	public override void Upgrade()
	{
		base.Log.DebugTag(8765588u, string.Format(CultureInfo.InvariantCulture, "{0} in database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		ExecuteSql(Microsoft.Search.Upgrade.SearchSettingsSqlScripts.AddTenantMoveTargetEndpointsTableSql);
	}
}
