using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.182.0")]
internal class AddWikiCat : SPSearchDatabaseAction
{
	public override string Description => "Add Wiki Category";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474455u, string.Format(CultureInfo.InvariantCulture, "AddWiiCategory changes on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchAdminSqlScripts.AddWikiCategory);
	}
}
