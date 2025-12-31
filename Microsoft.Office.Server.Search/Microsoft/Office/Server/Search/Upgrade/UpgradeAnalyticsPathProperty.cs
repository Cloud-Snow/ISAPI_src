using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.28.0")]
internal class UpgradeAnalyticsPathProperty : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Create AnalyticsPath managed property";

	public override void Upgrade()
	{
		base.Log.DebugTag(5022849u, string.Format(CultureInfo.InvariantCulture, "Create AnalyticsPath Property '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		string friendlyName = "AnalyticsPath";
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty(friendlyName);
	}
}
