using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.9.0")]
internal class AddChecksumRemoveFailedLinksDB : Microsoft.Office.Server.Search.Upgrade.SearchLinksDatabaseAction
{
	public override string Description => "Add checksum column and remove failed timestamp column from MSSSearchAnalytics table";

	public override void Upgrade()
	{
		base.Log.DebugTag(2466496u, string.Format(CultureInfo.InvariantCulture, "Adding checksum column and removing failed timestamp column from MSSSearchAnalytics table in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchLinksSqlScripts.AddChecksumRemoveFailedSearchAnalyticsLinksDB);
	}
}
