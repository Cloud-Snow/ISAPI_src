using System;
using System.Collections;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal;

internal sealed class SeoSettings : IDisposable
{
	internal const string SearchEnginePushURLs = "";

	internal const string BrowserTitleFieldName = "SeoBrowserTitle";

	internal const string MetaDescriptionFieldName = "SeoMetaDescription";

	internal const string KeywordsFieldName = "SeoKeywords";

	internal const string RobotsNoIndexFieldName = "RobotsNoIndex";

	internal const string ListItemIdQueryParam = "page";

	internal const string IncludeCustomMetaTagPropertyName = "seoincludecustommetatagpropertyname";

	internal const string CustomMetaTagPropertyName = "seocustommetatagpropertyname";

	internal const string EnableCanonicalLinkParametersPropertyName = "seoenablecanonicallinkparameterspropertyname";

	internal const string CanonicalLinkParameterListPropertyName = "seocanonicallinkparameterlistpropertyname";

	private const bool IncludeCustomMetaTagDefault = false;

	private const string CustomMetaTagDefault = "";

	private const string SitemapListDefault = "";

	internal const string RobotsTxtPropertyName = "xmlsitemaprobotstxtpropertyname";

	internal const string SitemapListPropertyName = "seositemaplistpropertyname";

	internal const string SitemapGeneratedPropertyName = "seositemapgeneratedpropertyname";

	private const bool EnableCanonicalLinkParametersDefaultValue = false;

	private const string CanonicalLinkParameterListDefaultValue = "";

	private const string RobotsTxtDefaultValue = "User-agent: *\r\n\r\nDisallow: /_layouts/\r\nDisallow: /_vti_bin/\r\nDisallow: /_catalogs/\r\n\r\n";

	private const bool SitemapGeneratedDefault = false;

	private bool includeCustomMetaTag;

	private string customMetaTag;

	private string publicSiteUrl;

	private SPSite site;

	internal static string CrawledPropertyPrefix = "ows_";

	internal static string CrawledPropertyCategory = "SharePoint";

	internal static bool CrawledPropertyIsNameEnum = false;

	internal static int CrawledPropertyStringType = 31;

	internal static int CrawledPropertyIntType = 23;

	internal static int CrawledPropertyBooleanType = 11;

	internal static Guid CrawledPropertyPropset => new Guid("00130329-0000-0130-c000-000000131346");

	internal string PublicSiteUrl
	{
		get
		{
			if (string.IsNullOrWhiteSpace(publicSiteUrl))
			{
				publicSiteUrl = GetPublicSiteUrl(site);
			}
			return publicSiteUrl;
		}
	}

	internal bool SitemapGenerated { get; set; }

	internal bool IncludeCustomMetaTag
	{
		get
		{
			return includeCustomMetaTag;
		}
		set
		{
			includeCustomMetaTag = value;
		}
	}

	internal string CustomMetaTag
	{
		get
		{
			return customMetaTag;
		}
		set
		{
			customMetaTag = value;
		}
	}

	internal bool CanonicalLinkParametersEnabled { get; set; }

	internal string[] CanonicalLinkParameterArray => CanonicalLinkParameters.Split(new string[1] { ";" }, StringSplitOptions.RemoveEmptyEntries);

	internal string CanonicalLinkParameters { get; set; }

	internal string RobotsTxt { get; set; }

	internal SeoSettings(SPSite site)
	{
		this.site = site;
		LoadProperties();
	}

	public static string PublicSitemapIndexUrl(SPSite site)
	{
		return GetPublicSiteUrl(site) + "/" + Sitemap.SitemapIndexFilename;
	}

	internal static string GetPublicSiteUrl(SPSite site)
	{
		if (CommonUtilities.TryGetHostHeaderUrl(site, SPUrlZone.Internet, out var url))
		{
			return url;
		}
		using SPSite sPSite = new SPSite(site.ID, SPUrlZone.Internet);
		return sPSite.Url;
	}

	internal static string GeneratedDateTimeString(SPSite site)
	{
		string generatedTimeString = string.Empty;
		CommonUtilities.RunWithElevatedSite(site, allowUnsafeUpdates: true, delegate(SPSite elevatedSite)
		{
			generatedTimeString = Resources.GetFormattedString("SitemapGeneratedComment", elevatedSite.RootWeb.RegionalSettings.TimeZone.UTCToLocalTime(DateTime.UtcNow).ToString("s", CultureInfo.InvariantCulture));
		});
		return generatedTimeString;
	}

	internal SeoSettings(SPSite site, SPContext spContext)
	{
		this.site = site;
		LoadPropertiesFromCache(spContext);
	}

	private static bool LoadProperty(IDictionary properties, string propName, bool defaultValue)
	{
		if (properties.Contains(propName))
		{
			return Convert.ToBoolean(properties[propName], CultureInfo.InvariantCulture);
		}
		return defaultValue;
	}

	private static bool LoadProperty(SPPropertyBag properties, string propName, bool defaultValue)
	{
		if (properties.ContainsKey(propName))
		{
			return Convert.ToBoolean(properties[propName], CultureInfo.InvariantCulture);
		}
		return defaultValue;
	}

	private static string LoadProperty(IDictionary properties, string propName, string defaultValue)
	{
		if (properties.Contains(propName))
		{
			return Convert.ToString(properties[propName], CultureInfo.InvariantCulture);
		}
		return defaultValue;
	}

	private static string LoadProperty(SPPropertyBag properties, string propName, string defaultValue)
	{
		if (properties.ContainsKey(propName))
		{
			return Convert.ToString(properties[propName], CultureInfo.InvariantCulture);
		}
		return defaultValue;
	}

	private void LoadPropertiesFromCache(SPContext spContext)
	{
		try
		{
			ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
			ICachedObjectFactory ofactory = managerForContextSite.ObjectFactory;
			ICachedArea cachedArea = ofactory.RootArea;
			if (cachedArea == null)
			{
				CommonUtilities.RunWithElevatedSite(site, allowUnsafeUpdates: false, delegate(SPSite elevatedSite)
				{
					using SPWeb web = elevatedSite.RootWeb;
					PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
					cachedArea = ofactory.CreateObject(publishingWeb);
				});
			}
			IncludeCustomMetaTag = LoadProperty(cachedArea.Properties, "seoincludecustommetatagpropertyname".ToLowerInvariant(), defaultValue: false);
			CustomMetaTag = LoadProperty(cachedArea.Properties, "seocustommetatagpropertyname".ToLowerInvariant(), "");
			RobotsTxt = LoadProperty(cachedArea.Properties, "xmlsitemaprobotstxtpropertyname".ToLowerInvariant(), "User-agent: *\r\n\r\nDisallow: /_layouts/\r\nDisallow: /_vti_bin/\r\nDisallow: /_catalogs/\r\n\r\n");
			CanonicalLinkParametersEnabled = LoadProperty(cachedArea.Properties, "seoenablecanonicallinkparameterspropertyname".ToLowerInvariant(), defaultValue: false);
			CanonicalLinkParameters = LoadProperty(cachedArea.Properties, "seocanonicallinkparameterlistpropertyname".ToLowerInvariant(), "");
			SitemapGenerated = LoadProperty(cachedArea.Properties, "seositemapgeneratedpropertyname".ToLowerInvariant(), defaultValue: false);
			publicSiteUrl = cachedArea.PublicSiteUrl;
		}
		catch (Exception)
		{
			string text = ((spContext == null) ? "NULL" : spContext.RootFolderUrl);
			ULS.SendTraceTag(1594834u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Failed loading SeoProperties from CachedAreaUtils. Root web URL : {0}", text);
		}
	}

	private void LoadProperties()
	{
		CommonUtilities.RunWithElevatedSite(site, allowUnsafeUpdates: false, delegate(SPSite elevatedSite)
		{
			using SPWeb sPWeb = elevatedSite.RootWeb;
			IncludeCustomMetaTag = LoadProperty(sPWeb.Properties, "seoincludecustommetatagpropertyname", defaultValue: false);
			CustomMetaTag = LoadProperty(sPWeb.Properties, "seocustommetatagpropertyname", "");
			RobotsTxt = LoadProperty(sPWeb.Properties, "xmlsitemaprobotstxtpropertyname", "User-agent: *\r\n\r\nDisallow: /_layouts/\r\nDisallow: /_vti_bin/\r\nDisallow: /_catalogs/\r\n\r\n");
			CanonicalLinkParametersEnabled = LoadProperty(sPWeb.Properties, "seoenablecanonicallinkparameterspropertyname", defaultValue: false);
			CanonicalLinkParameters = LoadProperty(sPWeb.Properties, "seocanonicallinkparameterlistpropertyname", "");
			SitemapGenerated = LoadProperty(sPWeb.Properties, "seositemapgeneratedpropertyname", defaultValue: false);
		});
	}

	internal void Update()
	{
		ULS.SendTraceTag(1594835u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Saving Seo features.");
		CommonUtilities.RunWithElevatedSite(site, allowUnsafeUpdates: true, delegate(SPSite elevatedSite)
		{
			using SPWeb sPWeb = elevatedSite.RootWeb;
			sPWeb.Properties["seoincludecustommetatagpropertyname"] = Convert.ToString(IncludeCustomMetaTag, CultureInfo.InvariantCulture);
			sPWeb.Properties["seocustommetatagpropertyname"] = Convert.ToString(CustomMetaTag, CultureInfo.InvariantCulture);
			sPWeb.Properties["seoenablecanonicallinkparameterspropertyname"] = Convert.ToString(CanonicalLinkParametersEnabled, CultureInfo.InvariantCulture);
			sPWeb.Properties["seocanonicallinkparameterlistpropertyname"] = Convert.ToString(CanonicalLinkParameters, CultureInfo.InvariantCulture);
			sPWeb.Properties["xmlsitemaprobotstxtpropertyname"] = Convert.ToString(RobotsTxt, CultureInfo.InvariantCulture);
			sPWeb.Properties["seositemapgeneratedpropertyname"] = Convert.ToString(SitemapGenerated, CultureInfo.InvariantCulture);
			sPWeb.Properties.Update();
		});
	}

	public void Dispose()
	{
	}
}
