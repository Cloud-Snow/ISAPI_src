using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.73.0")]
internal class UpdateAuthorsMPs : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Update the Author and DisplayAuthor MPs";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455684u, string.Format(CultureInfo.InvariantCulture, "Update for the Author and DisplayAuthor MPs on database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("Author");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("DisplayAuthor");
	}
}
