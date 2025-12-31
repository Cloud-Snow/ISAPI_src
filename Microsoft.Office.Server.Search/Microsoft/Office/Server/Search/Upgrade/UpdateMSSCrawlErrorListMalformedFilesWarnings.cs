using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.38.0")]
internal class UpdateMSSCrawlErrorListMalformedFilesWarnings : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Update the MSSCrawlErrorList table to include DocParser warnings for malformed files";

	public override void Upgrade()
	{
		base.Log.DebugTag(5894875u, string.Format(CultureInfo.InvariantCulture, "Added warnings for malformed files in MSSCrawlErrorList in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpdateMSSCrawlErrorListAddingDocParserMalformedFilesWarnings);
	}
}
