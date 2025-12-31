using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.1.0")]
internal class ProvisionPageImpressionTablesLinksDB : Microsoft.Office.Server.Search.Upgrade.SearchLinksDatabaseAction
{
	public override string Description => "Provision ProvisionPageImpressionTables tables";

	public override void Upgrade()
	{
		base.Log.DebugTag(2466460u, string.Format(CultureInfo.InvariantCulture, "Provision ProvisionPageImpressionTables tables '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchLinksSqlScripts.ProvisionPageImpressionTablesCmdString);
	}
}
