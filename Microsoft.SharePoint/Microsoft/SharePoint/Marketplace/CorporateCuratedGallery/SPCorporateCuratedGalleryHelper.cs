using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Marketplace.CorporateCuratedGallery;

internal class SPCorporateCuratedGalleryHelper
{
	internal static SPList GetOfficeExtensionCatalog(SPWeb web)
	{
		return GetListByTemplateFeatureId(web, "61E874CD-3AC3-4531-8628-28C3ACB78279");
	}

	internal static SPList GetListByTemplateFeatureId(SPWeb web, string templateFeatureId)
	{
		foreach (SPList list in web.Lists)
		{
			if (string.Equals(list.TemplateFeatureId.ToString(), templateFeatureId, StringComparison.OrdinalIgnoreCase))
			{
				return list;
			}
		}
		return null;
	}

	internal static string GenerateHostSiteUrl(SPWebApplication webApplication)
	{
		string text = SPResource.GetString(SPGlobal.ServerCulture, "DefaultInclusionName");
		SPPrefixCollection prefixes = webApplication.Prefixes;
		if (!prefixes.Contains(text))
		{
			text = null;
			foreach (SPPrefix item in prefixes)
			{
				if (item.PrefixType == SPPrefixType.WildcardInclusion)
				{
					text = item.Name;
					break;
				}
			}
			if (text == null)
			{
				ULS.SendTraceTag(525336u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "Cannot create a Corporate Gallery site since there is no inclusion defined for Web application {0}.", webApplication.GetResponseUri(SPUrlZone.Default));
				throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "NoInclusionDefinedForCreateSite"));
			}
		}
		return string.Format(CultureInfo.InvariantCulture, "/{0}/{1}", new object[2]
		{
			text,
			Guid.NewGuid().ToString()
		});
	}

	internal static bool CheckContentType(SPListItem listItem, string contentTypeIdString)
	{
		SPContentTypeId id = new SPContentTypeId(contentTypeIdString);
		object obj = listItem[GuidConstants.ContentTypeIDFieldID];
		if (obj != null && ((SPContentTypeId)obj).IsChildOf(id))
		{
			return true;
		}
		return false;
	}

	internal static string CalculateHash(Stream stream)
	{
		SHA512Managed sHA512Managed = new SHA512Managed();
		byte[] inArray = sHA512Managed.ComputeHash(stream);
		return Convert.ToBase64String(inArray);
	}

	internal static string GetUrlStringFromUrlField(SPListItem listItem, Guid fieldId)
	{
		string result = null;
		if (listItem.ParentList.Fields.Contains(fieldId))
		{
			SPField sPField = listItem.ParentList.Fields[fieldId];
			if (listItem[fieldId] is string value)
			{
				result = ((!(sPField.GetFieldValue(value) is SPFieldUrlValue sPFieldUrlValue)) ? null : SPEncode.UrlDecodeAsUrl(sPFieldUrlValue.Url));
			}
		}
		return result;
	}

	internal static DateTime ReadDateTimeFromDateTimeField(SPListItem listItem, Guid fieldId)
	{
		object objValue = listItem[fieldId];
		return (DateTime)SPFieldDateTime.GetDateTimeFromObject(listItem.ParentList.ParentWeb, SPDateFormat.DateTime, objValue, bToUtc: false);
	}

	internal static bool TryReadGuidFromField(SPListItem listItem, Guid fieldId, out Guid guid)
	{
		guid = Guid.Empty;
		string text = listItem[fieldId] as string;
		if (!string.IsNullOrWhiteSpace(text))
		{
			return Guid.TryParse(text, out guid);
		}
		return false;
	}

	internal static SPFeature EnsureSettingsFeature(SPWebApplication webApplication)
	{
		if (webApplication == null)
		{
			return null;
		}
		SPFeature sPFeature = webApplication.Features[GuidConstants.CorporateCuratedGallerySettingsFeatureID];
		if (sPFeature == null)
		{
			ULS.SendTraceTag(2213504u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "Activating Corporate Curated Gallery Settings feature on web application {0}.", webApplication.GetResponseUri(SPUrlZone.Default));
			webApplication.Features.Add(GuidConstants.CorporateCuratedGallerySettingsFeatureID);
			sPFeature = webApplication.Features[GuidConstants.CorporateCuratedGallerySettingsFeatureID];
			ULS.SendTraceTag(2213506u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Activating Corporate Curated Gallery Settings feature {0} on web application {1}.", (sPFeature == null) ? "failed" : "succeeded", webApplication.GetResponseUri(SPUrlZone.Default));
			if (sPFeature == null)
			{
				throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_ActivatingSettingsFeatureFailed"));
			}
			return sPFeature;
		}
		ULS.SendTraceTag(2213505u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "Corporate Curated Gallery Settings feature has already been activated on web application {0}.", webApplication.GetResponseUri(SPUrlZone.Default));
		return sPFeature;
	}

	internal static void UpdateViewFields(SPList list, int baseViewID, IList<string> viewFieldsToBeRemoved, IList<string> viewFieldsToBeAdded, SPLog log)
	{
		log.InfoTag(2474074u, "Update views with base view ID {0} for {1} on site {2}", baseViewID, list.Title, list.ParentWebUrl);
		string b = baseViewID.ToString(CultureInfo.InvariantCulture);
		int count = list.Views.Count;
		for (int i = 0; i < count; i++)
		{
			string text = string.Empty;
			try
			{
				SPView sPView = list.Views[i];
				text = sPView.Title;
				log.InfoTag(2474075u, "Updating view {0}", text);
				if (!string.Equals(sPView.BaseViewID, b, StringComparison.Ordinal))
				{
					continue;
				}
				foreach (string item in viewFieldsToBeRemoved)
				{
					if (sPView.ViewFields.Exists(item))
					{
						sPView.ViewFields.Delete(item);
					}
				}
				foreach (string item2 in viewFieldsToBeAdded)
				{
					if (!sPView.ViewFields.Exists(item2))
					{
						sPView.ViewFields.Add(item2);
					}
				}
				sPView.Update();
				log.InfoTag(2474076u, "Successfully update view {0}.", text);
			}
			catch (SPException exception)
			{
				log.WarningTag(2474077u, "Not able to update view {0}. Skip it.", exception, text);
			}
			catch (Exception exception2)
			{
				log.ErrorTag(2474078u, "Failed to update view {0}.", exception2, text);
				throw;
			}
		}
		log.InfoTag(2474079u, "Successfully updated all views with base view ID {0} for {1} on site {2}", baseViewID, list.Title, list.ParentWebUrl);
	}

	internal static void EnsureListOnQuickLaunch(SPWeb web, string featureId)
	{
		if (web == null)
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "NoWebException"));
		}
		SPList listByTemplateFeatureId = GetListByTemplateFeatureId(web, featureId);
		if (listByTemplateFeatureId == null)
		{
			ULS.SendTraceTag(2470562u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Cannot find list with template feature Id = '{0}' on web {1}. Skip adding it to quick launch.", featureId, web.Url);
		}
		else
		{
			listByTemplateFeatureId.OnQuickLaunch = true;
			listByTemplateFeatureId.Update();
		}
	}

	internal static string GetImageUrl(SPListItem listItem, SPWeb clientWeb, Guid fieldID, string corporateCatalogWebUriAuthority)
	{
		string text = GetUrlStringFromUrlField(listItem, fieldID);
		if (!string.IsNullOrWhiteSpace(text) && clientWeb != null)
		{
			Uri uri = new Uri(text, UriKind.Absolute);
			string leftPart = uri.GetLeftPart(UriPartial.Authority);
			if (string.Equals(leftPart, corporateCatalogWebUriAuthority, StringComparison.OrdinalIgnoreCase))
			{
				string text2 = Microsoft.SharePoint.Utilities.SPUtility.MakeLayoutsUrlCore(clientWeb, "AppCatalogImage.ashx", null, webRelative: false, localizable: false);
				text = text2 + "?" + SPHttpUtility.UrlKeyValueEncode("ImageUrl", text);
			}
		}
		return text;
	}
}
