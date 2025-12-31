using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.37.0")]
internal class PeopleSourceQueryTransform : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Add Query Transform for People Source";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455621u, string.Format(CultureInfo.InvariantCulture, "Add Query Transform for People Source in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.GetPeopleSourceQueryTransformProvisioningScript());
	}
}
