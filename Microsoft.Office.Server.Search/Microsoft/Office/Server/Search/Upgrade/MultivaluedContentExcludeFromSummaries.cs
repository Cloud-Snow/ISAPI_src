using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.7.0")]
internal class MultivaluedContentExcludeFromSummaries : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Make managed property ContentExcludeFromSummaries multi-valued.";

	public override void Upgrade()
	{
		base.Log.DebugTag(4323170u, string.Format(CultureInfo.InvariantCulture, "Make managed property ContentExcludeFromSummaries multi-valued in database {0}.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ContentExcludeFromSummaries");
	}
}
