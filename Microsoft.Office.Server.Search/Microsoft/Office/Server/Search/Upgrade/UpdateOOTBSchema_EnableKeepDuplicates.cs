using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.136.0")]
internal class UpdateOOTBSchema_EnableKeepDuplicates : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Update the schema for specific managed properties to keep duplicates";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455774u, string.Format(CultureInfo.InvariantCulture, "Updates the OOTB schema for managed properties in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("body");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("Contents");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ContentExcludeFromSummaries");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("RankingWeightName");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("RankingWeightHigh");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("RankingWeightLow");
	}
}
