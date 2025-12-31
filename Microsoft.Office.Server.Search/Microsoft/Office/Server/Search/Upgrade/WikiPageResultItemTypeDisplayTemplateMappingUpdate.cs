using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.18.0")]
internal class WikiPageResultItemTypeDisplayTemplateMappingUpdate : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Updates display template url in MSSResultItemType table";

	public override void Upgrade()
	{
		base.Log.DebugTag(4764556u, string.Format(CultureInfo.InvariantCulture, "Updating display template url in MSSResultItemType table in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		string sql = string.Format(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpdateResultTypeToDisplayTemplateMappingUpgradeScript, "~sitecollection/_catalogs/masterpage/Display Templates/Search/Item_WebPage.js", "Title,Author,Size,Path,Description,EditorOWSUSER,LastModifiedTime,CollapsingStatus,DocId,HitHighlightedSummary,HitHighlightedProperties,FileExtension,ViewsLifeTime,ParentLink,ViewsRecent,FileType,IsContainer,SecondaryFileExtension,DisplayAuthor,docaclmeta", "A7ED2E4C-FAC6-435A-B372-870D756B2B88");
		ExecuteSql(sql);
	}
}
