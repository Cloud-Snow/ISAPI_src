using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.169.0")]
internal class UpgradeSockitResultTypes : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Upgrades Sockit result types";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457625u, string.Format(CultureInfo.InvariantCulture, "Upgrading sockit result types in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.ProvisionOOBResultTypes);
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("DiscussionLikesCount");
	}
}
