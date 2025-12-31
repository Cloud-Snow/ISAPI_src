using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.229.0")]
internal class RemoveCrawledPropertiesWithControlCodes : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Remove existing crawled properties with control codes in the name";

	public override void Upgrade()
	{
		base.Log.DebugTag(2762454u, string.Format(CultureInfo.InvariantCulture, "{0} on database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.RemoveCrawledPropertiesWithControlCodes(SqlSession);
	}
}
