using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Marketplace.CorporateCuratedGallery;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPCorporateCatalogEventReceiver : SPItemEventReceiver
{
	public override void ItemAdded(SPItemEventProperties properties)
	{
		base.ItemAdded(properties);
		HandleItemAddedOrUpdated(properties.ListItem, categoryChanged: true);
	}

	public override void ItemUpdating(SPItemEventProperties properties)
	{
		base.ItemUpdating(properties);
		if (string.Compare(properties.AfterProperties["IsAutoHostedApp"].ToString(), properties.BeforeProperties["IsAutoHostedApp"].ToString(), StringComparison.CurrentCulture) != 0)
		{
			properties.Status = SPEventReceiverStatus.CancelWithError;
			properties.ErrorMessage = SPResource.GetString(CultureInfo.CurrentCulture, "CorpCuratedGalleryException_InvalidOperationToUpdateIsAutohostedApp");
			return;
		}
		string a = properties.BeforeProperties["AppVersion"] as string;
		string text = properties.AfterProperties["AppVersion"] as string;
		if (!string.Equals(a, text, StringComparison.Ordinal) && !IsValidVersionFormat(text))
		{
			properties.Status = SPEventReceiverStatus.CancelWithError;
			properties.ErrorMessage = SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_InvalidVersion", text);
			return;
		}
		string value = properties.BeforeProperties["vti_title"] as string;
		string text2 = properties.AfterProperties["vti_title"] as string;
		if (!string.IsNullOrWhiteSpace(value) && string.IsNullOrWhiteSpace(text2))
		{
			properties.Status = SPEventReceiverStatus.CancelWithError;
			properties.ErrorMessage = SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_InvalidTitle", text2);
			return;
		}
		string value2 = properties.BeforeProperties["AppMetadataLocale"] as string;
		string text3 = properties.AfterProperties["AppMetadataLocale"] as string;
		if (!string.IsNullOrEmpty(value2) && string.IsNullOrEmpty(text3))
		{
			properties.Status = SPEventReceiverStatus.CancelWithError;
			properties.ErrorMessage = SPResource.GetString(CultureInfo.CurrentUICulture, "CorpCuratedGalleryException_InvalidAppMetadataLocale", text3);
		}
	}

	public override void ItemUpdated(SPItemEventProperties properties)
	{
		base.ItemUpdated(properties);
		string a = properties.BeforeProperties["SharePointAppCategory"] as string;
		string b = properties.AfterProperties["SharePointAppCategory"] as string;
		SPListItem listItem = properties.ListItem;
		HandleItemAddedOrUpdated(listItem, !string.Equals(a, b, StringComparison.OrdinalIgnoreCase));
	}

	internal static void PromoteProperties(SPListItem listItem, Stream packageStream)
	{
		ULS.SendTraceTag(2097411u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "Promoting properties from App package.");
		SPAppPackageHelper sPAppPackageHelper = new SPAppPackageHelper(listItem.Web.Site.CompatibilityLevel);
		try
		{
			sPAppPackageHelper.LoadPackage(packageStream);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2421069u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Invalid SharePoint App package {0}. Error: {1}", listItem.File.Url, ex.Message);
			throw;
		}
		listItem[GuidConstants.ProductIDFieldID] = sPAppPackageHelper.ProductID;
		listItem[GuidConstants.VersionFieldID] = sPAppPackageHelper.Version.ToString();
		listItem[GuidConstants.AppSubtypeIDFieldID] = (int)sPAppPackageHelper.AppSubtype;
		listItem[GuidConstants.PrerequisitesFieldID] = sPAppPackageHelper.Prerequisites;
		listItem[GuidConstants.AppPermissionXMLFieldID] = sPAppPackageHelper.AppPermissionRequests;
		listItem[GuidConstants.IsAutoHostedAppFieldID] = sPAppPackageHelper.IsAutohostedApp;
		SPAppTitleInfo titleInfo = sPAppPackageHelper.TitleInfo;
		int language = (int)listItem.Web.Language;
		int locale = 0;
		listItem[GuidConstants.TitleInfoFieldID] = titleInfo.ToJson();
		UpdateSupportedLocales(listItem, sPAppPackageHelper.SupportedLocaleIds);
		if (!TryGetAppMetadataLocale(listItem, out locale))
		{
			IList<int> languageSupportedOnServer = GetLanguageSupportedOnServer(listItem.Web.Site, titleInfo.Languages);
			locale = ((!languageSupportedOnServer.Contains(language) && languageSupportedOnServer.Count != 0) ? languageSupportedOnServer[0] : language);
			listItem[GuidConstants.MetadataLocaleFieldID] = locale;
		}
		string title = titleInfo.GetTitle(locale);
		if (!string.IsNullOrWhiteSpace(title))
		{
			listItem[GuidConstants.TitleFieldID] = title;
			return;
		}
		ULS.SendTraceTag(2376738u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Unexpected, "Cannot find title for in the current language {0}, also default title is absent. Skip updating app title.", locale);
	}

	private static void UpdateSupportedLocales(SPListItem listItem, ReadOnlyCollection<int> supportedLocaleIds)
	{
		if (listItem == null)
		{
			throw new ArgumentNullException("listItem");
		}
		SPFieldMultiChoiceValue sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue();
		if (supportedLocaleIds != null)
		{
			foreach (int supportedLocaleId in supportedLocaleIds)
			{
				sPFieldMultiChoiceValue.Add(supportedLocaleId.ToString(CultureInfo.InvariantCulture));
			}
		}
		listItem[GuidConstants.AppSupportedLocalesFieldID] = sPFieldMultiChoiceValue;
		ULS.SendTraceTag(2480130u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Verbose, "Supported locales: {0}", sPFieldMultiChoiceValue.ToString());
	}

	private static IList<int> GetLanguageSupportedOnServer(SPSite site, IList<int> languageIds)
	{
		SPLanguageCollection globalInstalledLanguages = SPLanguageSettings.GetGlobalInstalledLanguages(site.CompatibilityLevel);
		IList<int> list = new List<int>();
		foreach (SPLanguage item in globalInstalledLanguages)
		{
			if (languageIds.Contains(item.LCID))
			{
				list.Add(item.LCID);
			}
		}
		return list;
	}

	private static bool TryGetAppMetadataLocale(SPListItem listItem, out int locale)
	{
		locale = 0;
		string text = listItem[GuidConstants.MetadataLocaleFieldID] as string;
		if (!string.IsNullOrWhiteSpace(text) && int.TryParse(text, out locale) && locale >= 0)
		{
			return true;
		}
		return false;
	}

	internal void HandleItemAddedOrUpdated(SPListItem listItem, bool categoryChanged)
	{
		if (categoryChanged)
		{
			UpdateCategory(listItem);
		}
		bool flag = true;
		bool flag2 = false;
		bool flag3 = false;
		bool eventFiringEnabled = base.EventFiringEnabled;
		try
		{
			string url = listItem.File.Url;
			using (Stream stream = listItem.File.OpenBinaryStream())
			{
				string text = SPCorporateCuratedGalleryHelper.CalculateHash(stream);
				string b = listItem[GuidConstants.AppPackageHashFieldID] as string;
				if (!string.Equals(text, b, StringComparison.Ordinal))
				{
					ULS.SendTraceTag(2097412u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "App package '{0}' has been changed.", url);
					flag2 = true;
					listItem[GuidConstants.AppPackageHashFieldID] = text;
					listItem[GuidConstants.IsValidAppPackageFieldID] = true;
					if (stream.CanSeek)
					{
						stream.Seek(0L, SeekOrigin.Begin);
						PromoteProperties(listItem, stream);
					}
					else
					{
						flag3 = true;
					}
				}
				else
				{
					flag = false;
					ULS.SendTraceTag(2097413u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "App package '{0}' has not been changed. Skip property promotion.", url);
					string text2 = listItem[GuidConstants.TitleInfoFieldID] as string;
					if (string.IsNullOrWhiteSpace(text2))
					{
						ULS.SendTraceTag(2421070u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "There is no title info for App package '{0}'.", url);
					}
					else
					{
						SPAppTitleInfo sPAppTitleInfo = SPAppTitleInfo.CreateFromJson(text2);
						int locale = 0;
						if (TryGetAppMetadataLocale(listItem, out locale))
						{
							string title = sPAppTitleInfo.GetTitle(locale);
							string b2 = listItem[GuidConstants.TitleFieldID] as string;
							if (!string.IsNullOrWhiteSpace(title) && !string.Equals(title, b2, StringComparison.CurrentCulture))
							{
								listItem[GuidConstants.TitleFieldID] = title;
								flag2 = true;
							}
						}
						else
						{
							ULS.SendTraceTag(2376739u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "The locale field value of App package '{0}' is invalid.", url);
						}
					}
				}
			}
			if (flag3)
			{
				using Stream packageStream = listItem.File.OpenBinaryStream();
				PromoteProperties(listItem, packageStream);
			}
			if (flag2)
			{
				base.EventFiringEnabled = false;
				listItem.SystemUpdate();
				ULS.SendTraceTag(2097414u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "Successfully promoted properties from App package '{0}'.", url);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(407684u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "Caught an exception while updating the properties of SharePoint App package {0}. Error: {1}", listItem.File.Url, ex);
			if (flag)
			{
				listItem[GuidConstants.IsValidAppPackageFieldID] = false;
			}
			base.EventFiringEnabled = false;
			listItem.SystemUpdate();
			throw;
		}
		finally
		{
			if (base.EventFiringEnabled != eventFiringEnabled)
			{
				base.EventFiringEnabled = eventFiringEnabled;
			}
		}
	}

	private static bool IsValidVersionFormat(string versionString)
	{
		if (string.IsNullOrEmpty(versionString) || !Version.TryParse(versionString, out var result))
		{
			result = null;
		}
		if (result == null || result.Build < 0 || result.Revision < 0)
		{
			return false;
		}
		return true;
	}

	private static void UpdateCategory(SPListItem listItem)
	{
		string text = listItem[GuidConstants.SPAppCategoryFieldID] as string;
		SPFieldChoice sPFieldChoice = listItem.ParentList.Fields[GuidConstants.SPAppCategoryFieldID] as SPFieldChoice;
		StringCollection choices = sPFieldChoice.Choices;
		if (!string.IsNullOrEmpty(text) && !choices.Contains(text))
		{
			choices.Add(text);
			sPFieldChoice.Update();
			ULS.SendTraceTag(2097415u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.Medium, "Successfully added new category {0} to the Corporate Catalog.", text);
		}
	}
}
