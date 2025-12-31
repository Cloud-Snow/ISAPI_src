using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.189.0")]
internal class ManagedPropertiesNotQueryable : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Remove Queryable from the managed property 'ManagedProperties'.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457673u, string.Format(CultureInfo.InvariantCulture, "Remove Queryable from the managed property 'ManagedProperties' in database {0}.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ManagedProperties");
	}
}
