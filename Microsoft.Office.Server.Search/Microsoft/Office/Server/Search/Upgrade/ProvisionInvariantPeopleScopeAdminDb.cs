using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.63.0")]
internal class ProvisionInvariantPeopleScopeAdminDb : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Provsion invariant version of the people scope.";

	public override void Upgrade()
	{
		base.Log.DebugTag(8198174u, string.Format(CultureInfo.InvariantCulture, "ProvisionInvariantPeopleScope in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.ProvsionInvariantPeopleScope(SqlSession);
	}
}
