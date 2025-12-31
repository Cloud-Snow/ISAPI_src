using System;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.56.0")]
internal class UpgradePointPublishing : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	private readonly Guid propertiesCategory = new Guid("64AE120F-487D-445A-8D5A-5258F99CB970");

	private readonly string thumbnailUrlProperty = "PictureThumbnailURL";

	public override string Description => "Add point publishing mapping for ThumbnailUrl from parsed properties and add pointpub extension to crawler";

	public override void Upgrade()
	{
		base.Log.DebugTag(6914327u, string.Format(CultureInfo.InvariantCulture, "{0} in database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		using (Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession))
		{
			oOTBSchemaDefinitionOSS.InsertCrawledProperty(propertiesCategory, thumbnailUrlProperty);
			oOTBSchemaDefinitionOSS.UpgradeManagedProperty(thumbnailUrlProperty);
			oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty(thumbnailUrlProperty);
		}
		base.Log.DebugTag(6914328u, string.Format(CultureInfo.InvariantCulture, "Add pointpub extension in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		string[] extensions = new string[1] { "pointpub" };
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.AddNewExtensionsToExtensionList(SqlSession, base.DatabaseSequence.SearchApplication.ApplicationName, extensions);
	}
}
