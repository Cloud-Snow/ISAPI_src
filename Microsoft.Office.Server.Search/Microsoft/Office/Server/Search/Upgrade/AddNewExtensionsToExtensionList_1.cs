using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.197.0")]
internal class AddNewExtensionsToExtensionList_1 : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "AddNewExtensionsToExtensionList_1";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457681u, string.Format(CultureInfo.InvariantCulture, "Update AddNewExtensionsToExtensionList_1 in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		string[] extensions = new string[8] { "ppsx", "pdf", "vsdx", "vssx", "vssm", "vsdm", "vstx", "vstm" };
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.AddNewExtensionsToExtensionList(SqlSession, base.DatabaseSequence.SearchApplication.ApplicationName, extensions);
	}
}
