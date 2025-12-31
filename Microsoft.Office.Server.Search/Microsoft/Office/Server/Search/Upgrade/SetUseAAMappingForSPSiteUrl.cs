using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.220.0")]
internal class SetUseAAMappingForSPSiteUrl : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Set the UseAAMapping property for SPSiteUrl.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2487245u, string.Format(CultureInfo.InvariantCulture, "Set the UseAAMapping property for SPSiteUrl in the database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("SPSiteURL");
	}
}
