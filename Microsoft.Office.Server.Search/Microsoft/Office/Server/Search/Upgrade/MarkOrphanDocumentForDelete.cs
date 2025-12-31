using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.7.0")]
internal class MarkOrphanDocumentForDelete : Microsoft.Office.Server.Search.Upgrade.SearchGathererDatabaseAction
{
	public override string Description => "Mark orphans int crawl DB for deletion";

	public override void Upgrade()
	{
		base.Log.DebugTag(5280391u, string.Format(CultureInfo.InvariantCulture, "Marking orphans for deletion in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchGathererSqlScripts.MarkOrphanDocumentForDelete);
	}
}
