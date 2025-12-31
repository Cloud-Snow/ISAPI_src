using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Marketplace.OfficeProxy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Marketplace.CorporateCuratedGallery;

internal class SPCorporateCatalogAppMetadata : SPAppMetadata
{
	internal static readonly Guid[] FieldIds = new Guid[17]
	{
		SPBuiltInFieldId.UniqueId,
		GuidConstants.ContentTypeIDFieldID,
		GuidConstants.AssetIDFieldID,
		GuidConstants.TitleFieldID,
		GuidConstants.DescriptionFieldID,
		GuidConstants.ShortDescriptionFieldID,
		GuidConstants.PublisherFieldID,
		GuidConstants.SPAppCategoryFieldID,
		GuidConstants.PrerequisitesFieldID,
		GuidConstants.MetadataLocaleFieldID,
		GuidConstants.VersionFieldID,
		GuidConstants.AppPermissionXMLFieldID,
		GuidConstants.IsDefaultMetadataLocaleFieldID,
		SPBuiltInFieldId.Created_x0020_Date,
		GuidConstants.ThumbnailUrlFieldID,
		GuidConstants.ProductIDFieldID,
		GuidConstants.AppSupportedLocalesFieldID
	};

	internal string Description { get; private set; }

	internal SPCorporateCatalogAppMetadata(SPListItem listItem, SPWeb clientWeb)
		: base(new Dictionary<string, object>())
	{
		CheckContentType(listItem);
		base.Catalog = SPAppMetadataCatalogType.Corporate;
		base.AssetId = listItem[GuidConstants.AssetIDFieldID] as string;
		base.ID = listItem.UniqueId.ToString();
		base.Title = listItem[GuidConstants.TitleFieldID] as string;
		base.ShortDescription = listItem[GuidConstants.ShortDescriptionFieldID] as string;
		base.Publisher = listItem[GuidConstants.PublisherFieldID] as string;
		base.CategoryID = listItem[GuidConstants.SPAppCategoryFieldID] as string;
		base.PreRequisites = listItem[GuidConstants.PrerequisitesFieldID] as string;
		base.Language = listItem[GuidConstants.MetadataLocaleFieldID] as string;
		base.Version = listItem[GuidConstants.VersionFieldID] as string;
		base.PermissionsXML = listItem[GuidConstants.AppPermissionXMLFieldID] as string;
		base.IsDefaultLanguage = (bool)listItem[GuidConstants.IsDefaultMetadataLocaleFieldID];
		Description = listItem[GuidConstants.DescriptionFieldID] as string;
		string fieldValue = listItem[GuidConstants.AppSupportedLocalesFieldID] as string;
		SPFieldMultiChoiceValue sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue(fieldValue);
		List<int> list = new List<int>();
		for (int i = 0; i < sPFieldMultiChoiceValue.Count; i++)
		{
			string text = sPFieldMultiChoiceValue[i];
			try
			{
				list.Add(int.Parse(text, CultureInfo.InvariantCulture));
			}
			catch (ArgumentNullException ex)
			{
				ULS.SendTraceTag(2486918u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "SPAppLanguagePrerequisite: RunLanguagePreRequisiteChecks: Could not parse locale {0}. Exception: {1}", text, ex.ToString());
			}
			catch (FormatException ex2)
			{
				ULS.SendTraceTag(2486919u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "SPAppLanguagePrerequisite: RunLanguagePreRequisiteChecks: Could not parse locale {0}. Exception: {1}", text, ex2.ToString());
			}
			catch (OverflowException ex3)
			{
				ULS.SendTraceTag(2486920u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "SPAppLanguagePrerequisite: RunLanguagePreRequisiteChecks: Could not parse locale {0}. Exception: {1}", text, ex3.ToString());
			}
		}
		base.SupportedLocales = new ReadOnlyCollection<int>(list);
		base.License = new OfficeLicense();
		object objValue = listItem[SPBuiltInFieldId.Created_x0020_Date];
		base.License.AppearanceDate = (DateTime)SPFieldDateTime.GetDateTimeFromObject(listItem.ParentList.ParentWeb, SPDateFormat.DateTime, objValue, bToUtc: false);
		Uri uri = new Uri(listItem.Web.Url, UriKind.Absolute);
		string leftPart = uri.GetLeftPart(UriPartial.Authority);
		base.ThumbnailUrl = SPCorporateCuratedGalleryHelper.GetImageUrl(listItem, clientWeb, GuidConstants.ThumbnailUrlFieldID, leftPart);
		if (!SPCorporateCuratedGalleryHelper.TryReadGuidFromField(listItem, GuidConstants.ProductIDFieldID, out var guid))
		{
			string text2 = listItem[GuidConstants.ProductIDFieldID] as string;
			ULS.SendTraceTag(1710280u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Invalid Product ID {0}", text2);
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_InvalidProductID", text2));
		}
		base.ProductId = guid;
	}

	private static void CheckContentType(SPListItem listItem)
	{
		if (!SPCorporateCuratedGalleryHelper.CheckContentType(listItem, "0x01010C"))
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGallery_InvalidContentType"));
		}
	}
}
