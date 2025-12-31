using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.213.0")]
internal class UpdatePeopleAndAuthoredDocumentsQueryTemplate : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Updates the query templates for People and Authored Documents";

	public override void Upgrade()
	{
		base.Log.DebugTag(2483979u, string.Format(CultureInfo.InvariantCulture, "Updates the query templates for People and Authored Documents in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.UpdatePeopleAndAuthoredDocumentsQueryTemplate);
	}
}
