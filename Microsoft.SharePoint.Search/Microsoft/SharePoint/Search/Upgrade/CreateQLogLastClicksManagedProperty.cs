using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.173.0")]
internal class CreateQLogLastClicksManagedProperty : SPSearchDatabaseAction
{
	public override string Description => "Create QLogLastClicks managed property";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474446u, string.Format(CultureInfo.InvariantCulture, "CreateQLogLastClicksManagedProperty upgrade on database '{0}'", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchAdminSqlScripts.CreateQLogLastClicksManagedProperty);
	}
}
