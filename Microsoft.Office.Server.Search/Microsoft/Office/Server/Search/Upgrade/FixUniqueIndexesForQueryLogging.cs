using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.20.0")]
internal class FixUniqueIndexesForQueryLogging : Microsoft.Office.Server.Search.Upgrade.SearchLinksDatabaseAction
{
	public override string Description => "Make indexes on pageImpressionId and resultDocId unique and make resultDocId bigint";

	public override void Upgrade()
	{
		base.Log.DebugTag(2466507u, string.Format(CultureInfo.InvariantCulture, "Make indexes on pageImpressionId and resultDocId unique and make resultDocId bigint in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchLinksSqlScripts.FixUniqueIndexesForQueryLogging);
	}
}
