using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.53.0")]
internal class UpdateSPSHideFromAddressListsManagedProperty : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	private const string ManagedProperty = "SPS-HideFromAddressLists";

	public override string Description => "Change datatype for managed property SPS-HideFromAddressLists.";

	public override void Upgrade()
	{
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		base.Log.DebugTag(6824524u, string.Format(CultureInfo.InvariantCulture, "Update datatype for managed property '{0}'.", new object[1] { "SPS-HideFromAddressLists" }));
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("SPS-HideFromAddressLists");
	}
}
