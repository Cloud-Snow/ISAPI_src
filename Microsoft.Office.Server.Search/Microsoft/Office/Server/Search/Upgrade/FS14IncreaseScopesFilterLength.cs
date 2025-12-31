using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.44.0")]
internal class FS14IncreaseScopesFilterLength : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "FS14 Increase Scopes Filter Length";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455628u, string.Format(CultureInfo.InvariantCulture, "FS14IncreaseScopesFilterLength changes on database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.FS14IncreaseScopesFilterLength);
	}
}
