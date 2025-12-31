using System.Globalization;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.177.0")]
internal class AddNewExtensionsToExtensionList : SPSearchDatabaseAction
{
	public override string Description => "Add New Extensions To Extension List";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474450u, string.Format(CultureInfo.InvariantCulture, "AddNewExtensionsToExtensionList changes on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		if (base.SearchServiceInstance != null)
		{
			string[] extensions = new string[10] { "odt", "odp", "ods", "xlsb", "zip", "csv", "nws", "one", "vdw", "dotx" };
			SearchAdminUtils.AddNewExtensionsToExtensionList(SqlSession, base.SearchServiceInstance.ApplicationName, extensions);
		}
	}
}
