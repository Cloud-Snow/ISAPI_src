using System;
using System.Text;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Lifecycle;
using Microsoft.SharePoint.Marketplace;
using Microsoft.SharePoint.Marketplace.CorporateCuratedGallery;
using Microsoft.SharePoint.Marketplace.OfficeProxy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal static class SPAppUtils
{
	internal static string GetListThumbnailAddress(SPList list, SPWeb web, SPOutOfBoxAppCatalog appCatalog)
	{
		SPListTemplateType baseTemplate = list.BaseTemplate;
		string text = appCatalog.GetHighResolutionImageUrl(list.ImageUrl, baseTemplate);
		if (text == null)
		{
			text = list.ImageUrl;
		}
		if (text == null)
		{
			text = SPUtility.GetWebLayoutsFolder(web) + "blank.gif";
		}
		return SPUtility.GetImageUrlWithLatestRevIfAppropriate(text);
	}

	internal static string GetGenericAppThumbnail(SPWeb web)
	{
		string imageName = SPUrlUtility.CombineUrl(SPUtility.GetWebLayoutsFolder(web), "images/spstorefrontappdefault.96x96x32.png");
		return SPUtility.GetImageUrlWithLatestRevIfAppropriate(imageName);
	}

	internal static string GetIconUrlForUI(SPAppInstance instance, SPCorporateCatalogAccessor cca, SPWeb web)
	{
		string iconUrlRelative = instance.IconUrlRelative;
		string text = null;
		if (iconUrlRelative != null && instance.Status == SPAppInstanceStatus.Installed)
		{
			string text2 = web.ServerRelativeUrl;
			if (!text2.EndsWith("/", StringComparison.Ordinal))
			{
				text2 += "/";
			}
			text = text2 + SPUtility.GetLayoutsFolder(web) + "/" + iconUrlRelative;
		}
		else
		{
			if (cca != null && !instance.InError && (instance.Status == SPAppInstanceStatus.Installing || instance.Status == SPAppInstanceStatus.Uninstalling || instance.Status == SPAppInstanceStatus.Upgrading || instance.Status == SPAppInstanceStatus.UpgradeCanceling) && instance.App.Source == SPAppSource.CorporateCatalog)
			{
				text = GetIconFromCorporateGallery(instance, cca, web);
			}
			if (string.IsNullOrEmpty(text))
			{
				string iconFallbackUrlAbsolute = instance.App.IconFallbackUrlAbsolute;
				if (iconFallbackUrlAbsolute == null)
				{
					return null;
				}
				text = iconFallbackUrlAbsolute;
			}
		}
		return SPUtility.GetImageUrlWithLatestRevIfAppropriate(text);
	}

	private static string GetIconFromCorporateGallery(SPAppInstance instance, SPCorporateCatalogAccessor cca, SPWeb web)
	{
		string imageName = null;
		if (cca == null)
		{
			return null;
		}
		SPAppMetadataDetail sPAppMetadataDetail = null;
		if (instance.App.ProductId != Guid.Empty)
		{
			try
			{
				sPAppMetadataDetail = cca.GetAppDetailsByProductID(instance.App.ProductId);
			}
			catch (Exception ex)
			{
				if (SPUtility.FIsFatalException(ex))
				{
					throw;
				}
				ULS.SendTraceTag(5269147u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "There was an error trying to get the app details for app with product id:{0} and app source:{1} in site with id:{2}." + ex.ToString(), instance.App.ProductId, instance.App.Source, web.ID);
			}
		}
		if (sPAppMetadataDetail == null)
		{
			ULS.SendTraceTag(5269148u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "There was an error trying to get the app details for app icon from site with id:{0}.", web.ID);
		}
		else if (sPAppMetadataDetail.BasicDetails != null)
		{
			imageName = sPAppMetadataDetail.BasicDetails.ThumbnailUrl;
		}
		return SPUtility.GetImageUrlWithLatestRevIfAppropriate(imageName);
	}

	internal static string GetFeatureThumbnail(SPFeature feature, SPWeb web)
	{
		string text = null;
		SPAppDisplayData sPAppDisplayData = null;
		if (feature.Definition != null)
		{
			sPAppDisplayData = feature.Definition.GetAppDisplayData(web.Locale);
		}
		if (sPAppDisplayData != null && sPAppDisplayData.ThumbnailUrl != null)
		{
			text = sPAppDisplayData.ThumbnailUrl.ToString();
			if (!text.StartsWith("http:", StringComparison.OrdinalIgnoreCase) && !text.StartsWith("https:", StringComparison.OrdinalIgnoreCase) && !text.StartsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				text = web.Url + "/" + text;
			}
		}
		return SPUtility.GetImageUrlWithLatestRevIfAppropriate(text);
	}

	internal static string GetFriendlyDateTime(DateTime dateTime, SPWeb web)
	{
		return SPUtility.FormatDate(web, DateTime.SpecifyKind(dateTime, DateTimeKind.Utc), SPDateFormat.DateTime, toWebLocalTime: true);
	}

	internal static string GetTarget(SPList list)
	{
		string text = null;
		try
		{
			if (list.BaseTemplate == SPListTemplateType.WebPageLibrary)
			{
				text = list.RootFolderUrl;
			}
			else
			{
				text = list.DefaultViewUrl;
				if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU25))
				{
					HttpContext current = HttpContext.Current;
					if (SPMobileUtility.IsMobilePageRequest(current, current.Request.Browser))
					{
						string mobileDefaultViewUrl = list.MobileDefaultViewUrl;
						if (!string.IsNullOrEmpty(mobileDefaultViewUrl))
						{
							text = mobileDefaultViewUrl;
						}
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5269149u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Exception in computing the target url of a list: " + ex.ToString());
			throw;
		}
		if (string.IsNullOrWhiteSpace(text))
		{
			text = "ListEdit.aspx?List=" + SPHttpUtility.HtmlUrlAttributeEncode(list.ID.ToString("B").ToUpper());
		}
		return text;
	}

	internal static string GetTarget(SPAppInstance instance, SPWeb web)
	{
		string text = null;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(SPHttpUtility.HtmlEncode(SPUtility.GetWebLayoutsFolder(web)));
		stringBuilder.Append("appredirect.aspx?instance_id=");
		stringBuilder.Append(SPHttpUtility.HtmlEncode(SPHttpUtility.UrlKeyValueEncode(instance.Id)));
		return stringBuilder.ToString();
	}

	internal static SPAppDisplayData GetAppDisplayData(SPFeature feature, SPWeb web)
	{
		return feature.Definition.GetAppDisplayData(web.Locale);
	}

	internal static string GetServerRelativeUrl(string url, SPWeb web)
	{
		return web.GetServerRelativeUrlFromUrl(url, includeQueryString: false, canonicalizeUrl: false);
	}

	internal static string GetTarget(SPFeature feature, SPWeb web)
	{
		string text = null;
		try
		{
			SPAppDisplayData appDisplayData = GetAppDisplayData(feature, web);
			return GetServerRelativeUrl(appDisplayData.LaunchUrl.ToString(), web);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5269150u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Exception in computing the target url of a feature: " + ex.ToString());
			throw;
		}
	}

	internal static string ResolveAppLaunchUrl(string launchUrl, string remoteAppUrl, string appWebUrl)
	{
		string url = launchUrl;
		url = ReplaceRemoteAppWebTokens(url, remoteAppUrl);
		url = ReplaceAppWebUrlTokens(url, appWebUrl);
		return ReplaceStandardTokens(url, appWebUrl);
	}

	private static string ReplaceRemoteAppWebTokens(string url, string remoteAppUrl)
	{
		string text = url;
		if (remoteAppUrl != null)
		{
			text = text.Replace("{RemoteAppUrl}", SPHttpUtility.UrlKeyValueEncode(remoteAppUrl));
			text = text.Replace("~remoteAppUrl", remoteAppUrl);
		}
		return text;
	}

	private static string ReplaceAppWebUrlTokens(string url, string appWebUrl)
	{
		string text = url;
		if (appWebUrl != null)
		{
			text = text.Replace("{AppWebUrl}", SPHttpUtility.UrlKeyValueEncode(appWebUrl));
			text = text.Replace("~appWebUrl", appWebUrl);
		}
		return text;
	}

	private static string ReplaceStandardTokens(string url, string appWebUrl)
	{
		string text = url;
		if (appWebUrl != null && text.Contains("{StandardTokens}"))
		{
			string newValue = "{StandardTokens}&SPAppWebUrl=" + SPHttpUtility.UrlKeyValueEncode(appWebUrl);
			text = text.Replace("{StandardTokens}", newValue);
		}
		return text;
	}

	internal static string GetTarget(TenantAppRecord app)
	{
		return ResolveAppLaunchUrl(app.LaunchUrl, app.RemoteAppUrl, app.AppWebFullUrl);
	}

	internal static string GetClickTarget(TenantAppRecord app, SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentException(null, "web");
		}
		string url = web.Url;
		if (url == null)
		{
			throw new InvalidOperationException();
		}
		StringBuilder stringBuilder = new StringBuilder(url);
		if (!url.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			stringBuilder.Append("/");
		}
		stringBuilder.Append(SPUtility.GetLayoutsFolder(web));
		stringBuilder.Append("/appredirect.aspx?client_id=");
		stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(app.OAuthId));
		stringBuilder.Append("&redirect_uri=");
		string target = GetTarget(app);
		stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(target));
		return stringBuilder.ToString();
	}
}
