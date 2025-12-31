using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.175.0")]
internal class MakeLastAnalyticsUpdateTimeDatetime : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Updates the OOTB schema to make the pre-existing LastAnalyticsUpdateTime managed property datetime type";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457631u, string.Format(CultureInfo.InvariantCulture, "Updates the OOTB schema to make the pre-existing LastAnalyticsUpdateTime managed property datetime type in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("LastAnalyticsUpdateTime");
	}
}
