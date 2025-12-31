using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.79.0")]
internal class UpdateMSSCrawlErrorInvalidDocumentTruncationWarnings : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Update the MSSCrawlErrorList table to include DocParser warnings for invalid document truncations";

	public override void Upgrade()
	{
		base.Log.DebugTag(9281632u, string.Format(CultureInfo.InvariantCulture, "Added warnings for invalid document truncations in MSSCrawlErrorList in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpdateMSSCrawlErrorListAddingInvalidDocumentTruncationWarnings);
	}
}
