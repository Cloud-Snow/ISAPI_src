using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.186.0")]
internal class SetUseAAMappingForUrlProperties : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Set the UseAAMapping property for fields storing URLs.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457670u, string.Format(CultureInfo.InvariantCulture, "Set the UseAAMapping property for fields storing URLs in the database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("PictureURL");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ServerRedirectedURL");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("PictureThumbnailURL");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ParentLink");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("SiteLogo");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("DefaultEncodingURL");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ExternalMediaURL");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("UserEncodingURL");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("deeplinks");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("AttachmentURI");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ServerRedirectedEmbedURL");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ServerRedirectedPreviewURL");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("PublishingImage");
	}
}
