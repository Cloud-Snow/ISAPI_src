using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.66.0")]
internal class HideDocPreviewAndLowLatencyUpdateGroupManagedPropertiesInAdminDatabase : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Update hidden flag based on OOTB schema for managed properties in lowlatency and docpreview update groups";

	public override void Upgrade()
	{
		base.Log.DebugTag(8393740u, string.Format(CultureInfo.InvariantCulture, "Updates the OOTB schema for LowLatency and DocPreview update groups"));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ViewCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("LikeCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("CommentCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ShareCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("DocumentPreviewMetadata");
	}
}
