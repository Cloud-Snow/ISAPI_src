using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.188.0")]
internal class MakeTaxCatScopeable : SPSearchDatabaseAction
{
	public override string Description => "Make taxonomy category create scopeable properties";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474461u, string.Format(CultureInfo.InvariantCulture, "MakeTaxCatScopeable changes on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchAdminSqlScripts.MakeTaxCatScopeable);
	}
}
