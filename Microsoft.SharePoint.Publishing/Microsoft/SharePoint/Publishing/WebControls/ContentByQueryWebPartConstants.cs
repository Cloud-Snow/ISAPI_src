using System;
using System.Text.RegularExpressions;

namespace Microsoft.SharePoint.Publishing.WebControls;

internal class ContentByQueryWebPartConstants
{
	public const string BeginsNewColumnXmlAttributeName = "__begincolumn";

	public const string BeginsNewGroupXmlAttributeName = "__begingroup";

	public const string ItemTemplateXmlAttributeName = "Style";

	public const string HeaderTemplateXmlAttributeName = "GroupStyle";

	public const string SiteNameXmlAttributeName = "__sitename";

	public const string SiteNameDataColumnName = "ProjectProperty.Title";

	public const string SitePropertyDataColumnNamePrefix = "ProjectProperty.";

	public const string FileRefDataColumnName = "FileRef";

	public const string ItemUrlXmlAttributeName = "LinkUrl";

	public const string ModifiedDataColumnName = "Modified";

	public const string PubDateXmlAttributeName = "PubDate";

	public const string SiteIdAttributeName = "SiteId";

	public const string WebUrlAttributeName = "WebUrl";

	public const string PageIdAttributeName = "PageId";

	public const string WebPartIdAttributeName = "WebPartId";

	public const string FeedPageUrlIdAttributeName = "FeedPageUrl";

	public const string FeedTitleIdAttributeName = "FeedTitle";

	public const string FeedEnabledIdAttributeName = "FeedEnabled";

	public const string FeedDescriptionIdAttributeName = "FeedDescription";

	public const string PageUrlIdAttributeName = "PageUrl";

	public const string SiteUrlIdAttributeName = "SiteUrl";

	public const string OnClickForWebRenderingColumnName = "OnClickForWebRendering";

	public const string FileExtensionXmlAttributeName = "FileExtension";

	public const string FileSizeXmlAttributeName = "FileSize";

	public const string PageUrlAttributeName = "CBQPageUrl";

	public const string QueryStringForFiltersAttributeName = "CBQPageUrlQueryStringForFilters";

	public const string RollupImageUrlXmlAttributeName = "ImageUrl";

	public const string RollupImageAltXmlAttributeName = "ImageUrlAltText";

	public const string RollupImageDataColumnName = "PublishingRollupImage";

	public const string DocumentIconImageUrlXmlAttributeName = "DocumentIconImageUrl";

	public const string DescriptionXmlAttributeName = "Description";

	public const string DescriptionDataColumnName = "Comments";

	public const string BlankTitle = "BlankTitle";

	public const string BlankGroup = "BlankGroup";

	public const string DataColumnTypes = "DataColumnTypes";

	public const string GroupField = "Group";

	public const string GroupFieldType = "GroupType";

	public const string ColumnWidth = "cbq_columnwidth";

	public const string IsGrouping = "cbq_isgrouping";

	public const string IsEditMode = "cbq_iseditmode";

	public const string ViewEmptyText = "cbq_viewemptytext";

	public const string ErrorText = "cbq_errortext";

	public const string ClientId = "ClientId";

	public const string Source = "Source";

	public const string RootSiteRef = "RootSiteRef";

	public const string UseCopyUtil = "UseCopyUtil";

	public const string ItemsHaveStreams = "ItemsHaveStreams";

	public const string TextType = "Text";

	public const string ContentType = "ContentType";

	public const string ContentTypeId = "ContentTypeId";

	public const string HiddenSlotsTitle = "HiddenSlots";

	public const string HiddenSlotID = "ID";

	public const string HiddenSlotWebID = "WebId";

	public const string HiddenSlotListID = "ListId";

	public const string FieldTypeImage = "Image";

	internal const int DefaultLimitNumberOfItems = 15;

	internal const int FilterAudiencesLimitIncreaseFactor = 5;

	internal static string titleColumnId = SPBuiltInFieldId.Title.ToString("B");

	internal static string idColumnId = SPBuiltInFieldId.ID.ToString("B");

	internal static string authorColumnId = SPBuiltInFieldId.Author.ToString("B");

	internal static string editorColumnId = SPBuiltInFieldId.Editor.ToString("B");

	internal static string createdColumnId = SPBuiltInFieldId.Created.ToString("B");

	internal static string fsobjTypeColumnId = SPBuiltInFieldId.FSObjType.ToString("B");

	internal static string fileRefColumnId = SPBuiltInFieldId.FileRef.ToString("B");

	internal static string permMaskColumnId = SPBuiltInFieldId.PermMask.ToString("B");

	internal static string progIdColumnId = SPBuiltInFieldId.ProgId.ToString("B");

	internal static string modifiedColumnId = SPBuiltInFieldId.Modified.ToString("B");

	internal static string previewColumnId = SPBuiltInFieldId.PreviewOnForm.ToString("B");

	internal static string fileSizeColumnId = SPBuiltInFieldId.File_x0020_Size.ToString("B");

	internal static string fileTypeColumnId = SPBuiltInFieldId.File_x0020_Type.ToString("B");

	internal static string rollupImageColumnId = FieldId.RollupImage.ToString("B");

	internal static string levelColumnId = SPBuiltInFieldId._Level.ToString("B");

	internal static string descriptionColumnId = FieldId.Description.ToString("B");

	internal static string titleColumnName = "Title";

	internal static string idColumnName = "ID";

	internal static string authorColumnName = "Author";

	internal static string editorColumnName = "Editor";

	internal static string createdColumnName = "Created";

	internal static string fsobjTypeColumnName = "FSObjType";

	internal static string fileRefColumnName = "FileRef";

	internal static string permMaskColumnName = "PermMask";

	internal static string progIdColumnName = "ProgId";

	internal static string modifiedColumnName = "Modified";

	internal static string previewColumnName = "PreviewOnForm";

	internal static string fileSizeColumnName = "File_x0020_Size";

	internal static string fileTypeColumnName = "File_x0020_Type";

	internal static string rollupImageColumnName = "PublishingRollupImage";

	internal static string levelColumnName = "_Level";

	internal static string descriptionColumnName = "Comments";

	internal static Guid catchAllId = new Guid("{F3B0ADF9-C1A2-4b02-920D-943FBA4B3611}");

	internal static string containsAllKeyString = "[containsall]";

	internal static string includeChildrenKeyString = "[includechildren]";

	internal static Regex pageFieldValueRegex = new Regex("^\\[[\\s]*PageFieldValue[\\s]*:(?<FieldGroupName>.+)\\]$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	private ContentByQueryWebPartConstants()
	{
	}
}
