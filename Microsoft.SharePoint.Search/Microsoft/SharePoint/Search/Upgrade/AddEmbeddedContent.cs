using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.178.0")]
internal class AddEmbeddedContent : SPSearchDatabaseAction
{
	public override string Description => "Add Embedded Content";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474451u, string.Format(CultureInfo.InvariantCulture, "AddEmbeddedContent changes on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchAdminSqlScripts.AddEmbeddedContent);
	}
}
