using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.14.0")]
internal class ImageResultTypeToDisplayTemplateMappingUpdate : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Updates Display template for Image result type: changes it from Generic to Image template.";

	public override void Upgrade()
	{
		base.Log.DebugTag(4585694u, string.Format(CultureInfo.InvariantCulture, "Updating Display template for Image result type in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		string sql = string.Format(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpdateResultTypeToDisplayTemplateMappingUpgradeScript, "~sitecollection/_catalogs/masterpage/Display Templates/Search/Item_Picture.js", "Title,Author,Size,Path,Description,EditorOWSUSER,LastModifiedTime,CollapsingStatus,DocId,HitHighlightedSummary,HitHighlightedProperties,FileExtension,ViewsLifeTime,ParentLink,ViewsRecent,FileType,IsContainer,SecondaryFileExtension,DisplayAuthor,docaclmeta,PictureHeight,PictureWidth,ImageDateCreated,PictureThumbnailURL,PictureURL", "AD8CD13E-DA4A-4EEC-B1E2-D449ECDD46CA");
		ExecuteSql(sql);
	}
}
