using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.185.0")]
internal class MakeDocAclMetaNoWordBreaker : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Updates the OOTB schema, removing the tokenizing of the docaclmeta managed property";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457669u, string.Format(CultureInfo.InvariantCulture, "Updates the OOTB schema, removing the tokenizing of the docaclmeta managed property in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("docaclmeta");
	}
}
