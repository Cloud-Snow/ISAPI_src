using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.187.0")]
internal class CreateQueryLogTextIndex : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Create IX_QueryLogText on MSSQLogQueryTerms";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457671u, string.Format(CultureInfo.InvariantCulture, "CreateQueryLogTextIndex in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.CreateQueryLogTextIndex);
	}
}
