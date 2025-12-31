using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.118.0")]
internal class DeletePageImpressionBlockNames : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Delete page impression block names";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455756u, string.Format(CultureInfo.InvariantCulture, "Deleting page impression block names on database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.DeletePageImpressionBlockNames);
	}
}
