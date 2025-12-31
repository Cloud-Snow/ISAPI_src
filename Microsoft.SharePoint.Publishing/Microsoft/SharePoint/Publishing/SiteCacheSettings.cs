using System;
using System.Collections;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Provides the current settings of the cache for the requested <see cref="T:Microsoft.SharePoint.SPSite" /> object.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SiteCacheSettings
{
	internal const string PropNamePrefix = "SCS__";

	internal const string PropNameEnableCache = "EnableCache";

	internal const string PropNameEnableDebuggingOutput = "EnableDebuggingOutput";

	internal const string PropNameAllowAreaPageOverrides = "AllowAreaPageOverrides";

	internal const string PropNameAllowLayoutPageOverrides = "AllowLayoutPageOverrides";

	internal const string PropNameAnonymousPageCacheProfileUrl = "AnonymousPageCacheProfileUrl";

	internal const string PropNameAuthenticatedPageCacheProfileUrl = "AuthenticatedPageCacheProfileUrl";

	internal const string PropNameMaxObjectCacheSize = "MaxObjectCacheSize";

	internal const string PropNameCreateCachePerRequest = "CreateCachePerRequest";

	internal const string PropNameObjectCacheFlushCount = "ObjectCacheFlushCount";

	internal const string PropNameBlobCacheFlushCount = "blobcacheflushcount";

	internal const string PropNameIsImportInProgress = "IsImportInProgress";

	internal const string PropNameLastImportStatusUpdateTicks = "LastImportStatusUpdateTicks";

	internal const string PropNameCBQFlushOnSiteChange = "CBQFlushOnSiteChange";

	internal const string PropNameCBQFlushOnTimeChange = "CBQFlushOnTimeChange";

	internal const string PropNameCBQTimeToLive = "CBQTimeToLive";

	internal const string PropNameCBQMultiplier = "CBQMultiplier";

	private bool enableCache;

	private bool enableDebuggingOutput;

	private bool allowAreaPageOverrides;

	private bool allowLayoutPageOverrides;

	private string anonymousPageCacheProfileUrl = "";

	private string authenticatedPageCacheProfileUrl = "";

	private int objectCacheSize = 10000;

	private bool createCachePerRequest;

	private bool isImportInProgress;

	private long lastImportStatusUpdateTicks;

	private int farmCacheFlushCount;

	private int farmBlobCacheFlushCount;

	private bool cbqFlushOnSiteChange;

	private bool cbqFlushOnTimeChange = true;

	private int cbqTimeToLive = 60;

	private int cbqMultiplier = 3;

	private static readonly long ImportCacheThrashPreventionFactor = TimeSpan.FromMinutes(5.0).Ticks;

	private static readonly long ImportStatusUpdateTimeoutThreshold = TimeSpan.FromMinutes(10.0).Ticks;

	/// <summary>Determines whether the output cache should be enabled.</summary>
	public bool EnableCache => enableCache;

	/// <summary>Determines whether debugging output is written to the response. </summary>
	/// <returns>true is a comment is added to the end of the request stream stating whether the output cache is enabled, and when the cache entry was created.</returns>
	public bool EnableDebuggingOutput => enableDebuggingOutput;

	/// <summary>Determines whether PublishingWeb objects can override the default cache profile.</summary>
	/// <returns>true if PublishingWeb objects can override the cache profile.</returns>
	public bool AllowPublishingWebPageOverrides => allowAreaPageOverrides;

	/// <summary>Gets a value that indicates whether <see cref="T:Microsoft.SharePoint.Publishing.PageLayout" /> objects can override the default cache profile.</summary>
	/// <returns>true if PageLayout objects can override the cache profile.</returns>
	public bool AllowLayoutPageOverrides => allowLayoutPageOverrides;

	internal bool CreateCachePerRequest => createCachePerRequest;

	/// <summary>Determines how much memory should be used by the object cache.</summary>
	public int ObjectCacheSize => objectCacheSize;

	internal int FarmCacheFlushCount => farmCacheFlushCount;

	internal int FarmBlobCacheFlushCount => farmBlobCacheFlushCount;

	/// <summary>Determines whether a content deployment import operation is currently in progress.</summary>
	public bool IsImportInProgress => isImportInProgress;

	internal long LastImportStatusUpdateTicks => lastImportStatusUpdateTicks;

	/// <summary>Determines whether a cached cross-list query result is used after any object in the site has changed.</summary>
	/// <returns>true if a cached cross-list query result is not used after any object in the site has changed.</returns>
	public bool CbqFlushOnSiteChange => cbqFlushOnSiteChange;

	/// <returns>true if cross-list queries are cached for a number of seconds equal to CbqTimeToLive; otherwise, false.</returns>
	public bool CbqFlushOnTimeChange => cbqFlushOnTimeChange;

	/// <summary>Determines the number of seconds that the cross-list query cache in the object cache should keep query results.</summary>
	public int CbqTimeToLive => cbqTimeToLive;

	/// <summary>Multiplies how many items should be requested on a cross-list query. </summary>
	public int CbqMultiplier => cbqMultiplier;

	internal long ImportCacheThrashPreventionFactorInTicks
	{
		get
		{
			if (IsImportInProgress)
			{
				if (checked(LastImportStatusUpdateTicks + ImportStatusUpdateTimeoutThreshold) < DateTime.UtcNow.Ticks)
				{
					ULS.SendTraceTag(926443116u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "SiteCacheSettings.IsImportInProgress flag is set to true, but import status has not been updated for a long time. ");
					return 0L;
				}
				return ImportCacheThrashPreventionFactor;
			}
			return 0L;
		}
	}

	private SiteCacheSettings()
	{
	}

	internal SiteCacheSettings(SPSite site)
	{
		Hashtable allProperties = site.RootWeb.AllProperties;
		Initialize(site, allProperties);
	}

	internal SiteCacheSettings(SPSite site, Hashtable properties)
	{
		Initialize(site, properties);
	}

	private void Initialize(SPSite site, Hashtable properties)
	{
		enableCache = CommonUtilities.GetBooleanProperty(properties, "EnableCache", defaultValue: false);
		enableDebuggingOutput = CommonUtilities.GetBooleanProperty(properties, "EnableDebuggingOutput", defaultValue: false);
		allowAreaPageOverrides = CommonUtilities.GetBooleanProperty(properties, "AllowAreaPageOverrides", defaultValue: false);
		allowLayoutPageOverrides = CommonUtilities.GetBooleanProperty(properties, "AllowLayoutPageOverrides", defaultValue: false);
		anonymousPageCacheProfileUrl = CommonUtilities.GetStringProperty(properties, "AnonymousPageCacheProfileUrl", null);
		authenticatedPageCacheProfileUrl = CommonUtilities.GetStringProperty(properties, "AuthenticatedPageCacheProfileUrl", null);
		objectCacheSize = CommonUtilities.GetIntProperty(properties, "MaxObjectCacheSize", 100);
		createCachePerRequest = CommonUtilities.GetBooleanProperty(properties, "CreateCachePerRequest", defaultValue: false);
		farmCacheFlushCount = CommonUtilities.GetIntProperty(properties, "ObjectCacheFlushCount", 0);
		farmBlobCacheFlushCount = CommonUtilities.GetIntProperty(site.WebApplication.Properties, "blobcacheflushcount", 0);
		isImportInProgress = CommonUtilities.GetBooleanProperty(properties, "IsImportInProgress", defaultValue: false);
		lastImportStatusUpdateTicks = CommonUtilities.GetLongProperty(properties, "LastImportStatusUpdateTicks", 0L);
		cbqFlushOnSiteChange = CommonUtilities.GetBooleanProperty(properties, "CBQFlushOnSiteChange", defaultValue: false);
		cbqFlushOnTimeChange = CommonUtilities.GetBooleanProperty(properties, "CBQFlushOnTimeChange", defaultValue: true);
		cbqMultiplier = CommonUtilities.GetIntProperty(properties, "CBQMultiplier", 3);
		cbqTimeToLive = CommonUtilities.GetIntProperty(properties, "CBQTimeToLive", 60);
	}

	/// <summary>Returns an object representing the site cache settings from the cache.</summary>
	/// <returns>A new cache settings object.</returns>
	/// <param name="site">Site that the cache belongs to.</param>
	public static SiteCacheSettings GetSiteCacheSettings(SPSite site)
	{
		return GetSiteCacheSettings(CacheManagerFactory.GetManager(site));
	}

	internal static SiteCacheSettings GetSiteCacheSettingsWithElevatedSPSite(SPSite elevatedSite, ICacheManager manager)
	{
		string siteCacheSettingsKey = GetSiteCacheSettingsKey(manager.SiteId);
		SiteCacheSettings siteCacheSettings = manager.RootWebItemCache[siteCacheSettingsKey] as SiteCacheSettings;
		if (siteCacheSettings == null)
		{
			siteCacheSettings = new SiteCacheSettings(elevatedSite, elevatedSite.RootWeb.AllProperties);
			manager.RootWebItemCache[siteCacheSettingsKey] = siteCacheSettings;
		}
		return siteCacheSettings;
	}

	internal static SiteCacheSettings GetSiteCacheSettings(ICacheManager cacheManager)
	{
		string siteCacheSettingsKey = GetSiteCacheSettingsKey(cacheManager.SiteId);
		SiteCacheSettings siteCacheSettings = (siteCacheSettings = cacheManager.RootWebItemCache[siteCacheSettingsKey] as SiteCacheSettings);
		if (siteCacheSettings == null)
		{
			SPSite sPSite = null;
			try
			{
				sPSite = cacheManager.ObjectFactory.SuperUserSite;
				siteCacheSettings = new SiteCacheSettings(sPSite, sPSite.RootWeb.AllProperties);
				cacheManager.RootWebItemCache[siteCacheSettingsKey] = siteCacheSettings;
			}
			catch (COMException ex)
			{
				using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SiteCacheSettings-GetSiteCacheSettings", TaggingUtilities.ReserveTag(8943203u), TaggingUtilities.ReserveTag(8943232u), TaggingUtilities.ReserveTag(8943233u)))
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8943234u), ex);
				}
				throw;
			}
			finally
			{
				CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPSite);
			}
		}
		return siteCacheSettings;
	}

	private static string GetSiteCacheSettingsKey(Guid siteId)
	{
		return "SCS__" + siteId.ToString();
	}

	/// <summary>Identifier (ID) of the anonymous page output cache profile for this area. </summary>
	/// <returns>An integer that represents the ID of the cache profile. This is the ID of the list item in the Cache Profiles list.</returns>
	/// <param name="site">Site that the cache belongs to.</param>
	public int GetAnonymousPageCacheProfileId(SPSite site)
	{
		return CacheProfileFactory.GetCacheProfileIdFromUrl(site, anonymousPageCacheProfileUrl);
	}

	/// <summary>Identifier (ID) of the authenticated page output cache profile for this area. </summary>
	/// <returns>An integer that represents the ID of the cache profile. This is the ID of the list item in the Cache Profiles list.</returns>
	/// <param name="site">Site that the cache belongs to.</param>
	public int GetAuthenticatedPageCacheProfileId(SPSite site)
	{
		return CacheProfileFactory.GetCacheProfileIdFromUrl(site, authenticatedPageCacheProfileUrl);
	}
}
