using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.21.0")]
internal class HideDocPreviewAndLowLatencyUpdateGroupManagedProperties : Microsoft.Office.Server.Search.Upgrade.SearchSettingsDatabaseAction
{
	public override string Description => "Update hidden flag based on OOTB schema for managed properties in LowLatency and DocPreview update groups";

	public override void Upgrade()
	{
		base.Log.DebugTag(8393741u, string.Format(CultureInfo.InvariantCulture, "Updates the OOTB schema for lowlatency and docpreview update groups"));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ViewCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("LikeCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("CommentCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ShareCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("DocumentPreviewMetadata");
	}
}
