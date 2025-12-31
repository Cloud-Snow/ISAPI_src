using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class SPSiteCache
{
	private static SPVolatileCache<Guid, SPVolatileCache<string, SPSiteLookupInfo>> s_LookupCache = new SPVolatileCache<Guid, SPVolatileCache<string, SPSiteLookupInfo>>("Site Lookup Cache");

	private static SPVolatileCache<Guid, SPSiteLookupInfo> s_LookupIdCache = new SPVolatileCache<Guid, SPSiteLookupInfo>("Site Id Lookup Cache");

	private static SPVolatileCache<string, SPSiteMultiUrlLookupInfo> s_HostHeaderLookupCache = new SPVolatileCache<string, SPSiteMultiUrlLookupInfo>("Host Header Site Lookup Cache");

	internal static bool s_ClearCachesOnNextAccess;

	private static SPSiteFileSystemCache fsCache = null;

	private static bool s_CacheInvalidatorsInitialized = false;

	private static int s_minuteLastLogged = -1;

	private static int s_hourLastLogged = -1;

	internal static bool IsFileSystemCacheEnabled
	{
		get
		{
			if (!SPFarm.CheckFlag(ServerDebugFlags.DisableFileSystemSiteCache))
			{
				return null != SPWebService.ContentService.SiteMapDatabase;
			}
			return false;
		}
	}

	internal static SPSiteFileSystemCache FSCache
	{
		get
		{
			if (fsCache == null)
			{
				fsCache = new SPSiteFileSystemCache();
				fsCache.Initialize();
			}
			return fsCache;
		}
	}

	internal static SPSiteLookupFileSystemCache SiteLookupFSCache => FSCache.SiteLookupCache;

	internal static SPSiteIdLookupFileSystemCache SiteIdLookupFSCache => FSCache.SiteIdLookupCache;

	internal static SPSiteMultiUrlLookupFileSystemCache SiteMultiUrlLookupFSCache => FSCache.SiteMultiUrlLookupCache;

	public static bool Enabled
	{
		set
		{
			s_HostHeaderLookupCache.Enabled = (s_LookupCache.Enabled = (s_LookupIdCache.Enabled = value));
			if (!value)
			{
				ClearAllCaches();
			}
		}
	}

	internal static event SPSiteCacheChangeEventHandler SiteCacheChanged;

	internal static event SPSiteCacheChangeEventHandler SiteCacheDeleted;

	public static bool Lookup(Uri requestUrl, SPWebApplication application, SPUrlZone zone, out SPSiteLookupInfo result, out string rootUrl, out string redirectUrl)
	{
		rootUrl = null;
		result = new SPSiteLookupInfo();
		redirectUrl = null;
		string text = HttpUtility.UrlDecode(requestUrl.AbsolutePath);
		bool flag = false;
		rootUrl = application.Prefixes.FindSiteRoot(text);
		if (rootUrl != null)
		{
			if (!application.Farm.ServerDebugFlags.Contains(25023) || SPAlternateUrl.LookupCore(requestUrl, application.Farm) != null || SPServer.IsLocalAddress(requestUrl.Host, tryDnsLookup: false))
			{
				flag = LookupInCacheAndDatabase(application, rootUrl, ref result);
			}
			else
			{
				ULS.SendTraceTag(6584149u, ULSCat.msoulscat_WSS_Configuration, ULSTraceLevel.Medium, "Skipping SPSiteCache.Lookup of server-relative [{0}] for request [{1}] in [{2}]", rootUrl, requestUrl, application);
			}
		}
		if (!flag)
		{
			SPAlternateUrl redirectUrl2 = application.AlternateUrls.GetRedirectUrl(zone);
			if (redirectUrl2 != null)
			{
				StringBuilder stringBuilder = new StringBuilder(redirectUrl2.Uri.GetLeftPart(UriPartial.Authority));
				stringBuilder.Append(text);
				redirectUrl = stringBuilder.ToString();
			}
		}
		return flag;
	}

	public static bool InvalidateCacheEntry(Uri uri, Guid siteId)
	{
		bool flag = false;
		bool flag2 = false;
		bool flag3 = false;
		SPWebApplication sPWebApplication = SPWebApplication.Lookup(uri, fallbackToHttpContext: false, skipFillFileSystemCache: true);
		if (sPWebApplication != null)
		{
			string hostHeaderLookupKey = SPSite.GetHostHeaderLookupKey(uri, sPWebApplication.Farm);
			string lookupString = GetLookupString(hostHeaderLookupKey, SPHostHeaderSiteUri.SchemeFromUri(uri));
			flag3 = ClearSiteMultiUrlCacheEntry(lookupString);
			if (!flag3 && Lookup(uri, sPWebApplication, SPUrlZone.Default, out var result, out var rootUrl, out var _))
			{
				SPVolatileCache<string, SPSiteLookupInfo> sPVolatileCache = s_LookupCache[sPWebApplication.Id];
				if (sPVolatileCache != null)
				{
					flag = sPVolatileCache.Invalidate(rootUrl);
					if (flag)
					{
						if (IsFileSystemCacheEnabled)
						{
							string combinedSitePathKey = SPSiteFileSystemCacheHelper.GetCombinedSitePathKey(sPWebApplication.Id, rootUrl);
							SiteLookupFSCache.Remove(combinedSitePathKey);
						}
						SPWeb sPWeb = SPControl.TryGetContextWeb(HttpContext.Current);
						if (sPWeb != null && sPWeb.Site.WebApplication.Id.Equals(sPWebApplication.Id))
						{
							sPWeb.Site.SiteId = result.SiteId;
							sPWeb.Site.ContentDatabaseId = result.DatabaseId;
						}
					}
				}
			}
		}
		flag2 = ClearLookupIdCacheEntry(siteId);
		if (!flag && !flag2)
		{
			return flag3;
		}
		return true;
	}

	internal static void InitializeCacheInvalidators()
	{
		if (s_CacheInvalidatorsInitialized)
		{
			return;
		}
		using (SPInitializeOnceLock.AcquireWriterLock())
		{
			if (!s_CacheInvalidatorsInitialized)
			{
				ULS.SendTraceTag(6304791u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Initializing SiteCache invalidators");
				SiteCacheChanged += InvalidateCache;
				SiteCacheDeleted += InvalidateCache;
				s_CacheInvalidatorsInitialized = true;
			}
		}
	}

	internal static void FireSiteCacheChangeEvent(string cacheFileFullPath, SPSiteCacheEntryChangeEvent evt)
	{
		SPSiteCacheChangeEventHandler sPSiteCacheChangeEventHandler = null;
		SPSiteCacheEntryChangeEvent sPSiteCacheEntryChangeEvent = SPSiteCacheEntryChangeEvent.Create;
		switch (evt)
		{
		case SPSiteCacheEntryChangeEvent.Change:
			sPSiteCacheChangeEventHandler = SPSiteCache.SiteCacheChanged;
			sPSiteCacheEntryChangeEvent = SPSiteCacheEntryChangeEvent.Change;
			break;
		case SPSiteCacheEntryChangeEvent.Delete:
			sPSiteCacheChangeEventHandler = SPSiteCache.SiteCacheDeleted;
			sPSiteCacheEntryChangeEvent = SPSiteCacheEntryChangeEvent.Delete;
			break;
		}
		if (sPSiteCacheChangeEventHandler != null)
		{
			string name = string.Format(CultureInfo.InvariantCulture, "FireSiteCacheChangeEvent {0} - {1}", new object[2] { cacheFileFullPath, sPSiteCacheEntryChangeEvent });
			using (new SPTaskUsageMonitoredScope(null, name, TraceSeverity.Verbose))
			{
				SPSiteCacheEntryChangeEventArgs e = new SPSiteCacheEntryChangeEventArgs(SPFarm.Local, cacheFileFullPath, sPSiteCacheEntryChangeEvent);
				sPSiteCacheChangeEventHandler(SPFarm.Local, e);
			}
		}
	}

	private static void InvalidateCache(object sender, SPSiteCacheEntryChangeEventArgs e)
	{
		if (IsFileSystemCacheEnabled)
		{
			ULS.SendTraceTag(6304792u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "Invalidate file system site cache entry of type {0}", e.SubCacheType.ToString());
			if (e.SubCacheType == typeof(SPSiteLookupFileSystemCache))
			{
				s_LookupCache[(Guid)e.LookupKey[1]]?.Invalidate((string)e.LookupKey[0]);
			}
			else if (e.SubCacheType == typeof(SPSiteIdLookupFileSystemCache))
			{
				s_LookupIdCache.Invalidate((Guid)e.LookupKey[0]);
			}
			else if (e.SubCacheType == typeof(SPSiteMultiUrlLookupFileSystemCache))
			{
				s_HostHeaderLookupCache.Invalidate((string)e.LookupKey[0]);
			}
			else
			{
				ULS.ShipAssertTag(6304793u, ULSCat.msoulscat_WSS_Topology, false, "Unknown file system site cache type.");
			}
		}
	}

	public static bool LookupInCache(SPVolatileCache<string, SPSiteLookupInfo> cache, string serverRelativeUrl, ref SPSiteLookupInfo retval)
	{
		if (cache == null)
		{
			return false;
		}
		ULS.SendTraceTag(6678111u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Verbose, "Looking up {0} in in-memory cache.", serverRelativeUrl);
		retval = cache[serverRelativeUrl];
		if (retval != null)
		{
			return retval.SiteId != Guid.Empty;
		}
		return false;
	}

	internal static bool LookupInFileSystemCache(SPWebApplication application, string serverRelativeUrl, ref SPSiteLookupInfo result)
	{
		string combinedSitePathKey = SPSiteFileSystemCacheHelper.GetCombinedSitePathKey(application.Id, serverRelativeUrl);
		ULS.SendTraceTag(6678112u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Medium, "Looking up {0} with key {1} in file system cache.", serverRelativeUrl, combinedSitePathKey);
		using (SPMonitoredScopeFactory.Create(TaggingUtilities.ReserveTag(6870858u), ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Verbose, "SPSiteCache.LookupInFileSystemCache", new SPExecutionTimeCounter(5u), new SPCPUCycleCounter()))
		{
			result = SiteLookupFSCache[combinedSitePathKey];
		}
		return result != null;
	}

	public static bool LookupInDatabase(SPWebApplication application, string serverRelativeUrl, ref SPSiteLookupInfo result)
	{
		ULS.SendTraceTag(6678113u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.High, "Looking up {0} in database.", serverRelativeUrl);
		result = application.ConfigurationDatabase.LookupSite(application, serverRelativeUrl);
		return result != null;
	}

	public static bool LookupInCacheAndDatabase(SPWebApplication application, string rootUrl, ref SPSiteLookupInfo result)
	{
		SPVolatileCache<string, SPSiteLookupInfo> sPVolatileCache = s_LookupCache[application.Id];
		if (LookupInCache(sPVolatileCache, rootUrl, ref result) && application.ContentDatabases[result.DatabaseId] != null)
		{
			return true;
		}
		if (IsFileSystemCacheEnabled && LookupInFileSystemCache(application, rootUrl, ref result) && application.ContentDatabases[result.DatabaseId] != null)
		{
			if (sPVolatileCache == null)
			{
				SPVolatileCache<string, SPSiteLookupInfo> sPVolatileCache2 = (s_LookupCache[application.Id] = new SPVolatileCache<string, SPSiteLookupInfo>("Site Lookup SubCache for " + application.Name));
				sPVolatileCache = sPVolatileCache2;
			}
			sPVolatileCache[rootUrl] = result;
			return true;
		}
		if (LookupInDatabase(application, rootUrl, ref result))
		{
			if (sPVolatileCache == null)
			{
				SPVolatileCache<string, SPSiteLookupInfo> sPVolatileCache4 = (s_LookupCache[application.Id] = new SPVolatileCache<string, SPSiteLookupInfo>("Site Lookup SubCache for " + application.Name));
				sPVolatileCache = sPVolatileCache4;
			}
			sPVolatileCache[rootUrl] = result;
			if (IsFileSystemCacheEnabled)
			{
				string combinedSitePathKey = SPSiteFileSystemCacheHelper.GetCombinedSitePathKey(application.Id, rootUrl);
				SiteLookupFSCache[combinedSitePathKey] = result;
			}
			return true;
		}
		return false;
	}

	public static SPSiteLookupInfo LookupById(Guid id, SPFarm farm)
	{
		ULS.SendTraceTag(6678114u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Medium, "Looking up SPSite by ID {0} in memory.", id);
		SPSiteLookupInfo sPSiteLookupInfo = s_LookupIdCache[id];
		if (sPSiteLookupInfo == null)
		{
			if (farm == null)
			{
				throw new InvalidOperationException(SPResource.GetString("OperationInvalidInRemoteFarm"));
			}
			if (IsFileSystemCacheEnabled)
			{
				ULS.SendTraceTag(6678115u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Medium, "Looking up SPSite by ID {0} in file system cache.", id);
				sPSiteLookupInfo = SiteIdLookupFSCache[id];
				if (sPSiteLookupInfo != null)
				{
					s_LookupIdCache[id] = sPSiteLookupInfo;
				}
			}
			if (sPSiteLookupInfo == null)
			{
				ULS.SendTraceTag(6678144u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.High, "Looking up SPSite by ID {0} in database.", id);
				sPSiteLookupInfo = farm.ConfigurationDatabase.LookupSite(id);
				if (sPSiteLookupInfo != null)
				{
					s_LookupIdCache[id] = sPSiteLookupInfo;
					if (IsFileSystemCacheEnabled)
					{
						SiteIdLookupFSCache[id] = sPSiteLookupInfo;
					}
				}
			}
		}
		return sPSiteLookupInfo;
	}

	internal static string GetLookupString(string hostHeaderLookupKey, SPHostHeaderSiteUriScheme scheme)
	{
		SPWebService contentService = SPWebService.ContentService;
		if (contentService == null)
		{
			throw new InvalidOperationException();
		}
		if (contentService.RequestRoutingMode == SPRequestRoutingMode.HostHeaderSiteBasedMultiUrl)
		{
			return SPHostHeaderSiteUri.GetSchemeString(scheme) + Uri.SchemeDelimiter + hostHeaderLookupKey;
		}
		return hostHeaderLookupKey;
	}

	public static ISPSiteLookupInfo LookupHostHeaderSite(Uri requestUri, SPFarm farm)
	{
		return LookupHostHeaderSite(requestUri, farm, skipFillFileSystemCache: false);
	}

	internal static ISPSiteLookupInfo LookupHostHeaderSite(Uri requestUri, SPFarm farm, bool skipFillFileSystemCache)
	{
		Guid guid = Guid.Empty;
		SPSiteLookupInfo sPSiteLookupInfo = null;
		SPSiteMultiUrlLookupInfo sPSiteMultiUrlLookupInfo = null;
		SPHostHeaderSiteUriScheme scheme = SPHostHeaderSiteUri.SchemeFromUri(requestUri);
		SPAppSiteLookupInfoRequestContainer sPAppSiteLookupInfoRequestContainer = null;
		bool flag = false;
		string appSiteDomainPrefix = null;
		string subscriptionName = null;
		string appSiteDomainId = null;
		string appWebDomainId = null;
		string text = null;
		string text2 = null;
		LogSiteMapCacheSize(farm);
		text = SPSite.GetHostHeaderLookupKey(requestUri, farm);
		flag = SPUtility.IsAppWebUrl(requestUri, SPUtility.AppWebUrlParsing.AppSiteDomainPrefix | SPUtility.AppWebUrlParsing.SubscriptionName, ref appSiteDomainPrefix, ref subscriptionName, ref appSiteDomainId, ref appWebDomainId, verifyAppDomain: true);
		if (flag)
		{
			text2 = GetLookupString(appSiteDomainPrefix, scheme);
		}
		else
		{
			if (text.Length > 128)
			{
				return null;
			}
			text2 = GetLookupString(text, scheme);
		}
		ULS.SendTraceTag(6624736u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Verbose, "LookupHostHeaderSite: Checking in memory cache for lookup string {0} for request Uri {1}.", text2, requestUri.ToString());
		sPSiteMultiUrlLookupInfo = s_HostHeaderLookupCache[text2];
		if (sPSiteMultiUrlLookupInfo != null)
		{
			guid = sPSiteMultiUrlLookupInfo.SiteId;
			if (guid != Guid.Empty)
			{
				sPSiteLookupInfo = s_LookupIdCache[guid];
				if (sPSiteLookupInfo != null)
				{
					if (!flag)
					{
						return sPSiteLookupInfo;
					}
					sPAppSiteLookupInfoRequestContainer = SPAppSiteLookupInfoRequestContainer.Create(farm, sPSiteLookupInfo, sPSiteMultiUrlLookupInfo, subscriptionName, requestUri);
					if (sPAppSiteLookupInfoRequestContainer != null)
					{
						SetAppRequestState(HttpContext.Current);
						return sPAppSiteLookupInfoRequestContainer;
					}
					ClearLookupIdCacheEntry(guid);
					sPSiteLookupInfo = null;
				}
			}
		}
		if ((guid == Guid.Empty || sPSiteLookupInfo == null) && IsFileSystemCacheEnabled)
		{
			ULS.SendTraceTag(6624737u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "LookupHostHeaderSite: Checking file system cache for lookup string {0} for request Uri {1}.", text2, requestUri.ToString());
			using (SPMonitoredScopeFactory.Create(TaggingUtilities.ReserveTag(6870859u), ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Verbose, "Looking up HostHeaderSite in file system cachee", new SPExecutionTimeCounter(5u), new SPCPUCycleCounter()))
			{
				sPSiteMultiUrlLookupInfo = SiteMultiUrlLookupFSCache[text2];
				if (sPSiteMultiUrlLookupInfo != null)
				{
					guid = sPSiteMultiUrlLookupInfo.SiteId;
					if (guid != Guid.Empty)
					{
						sPSiteLookupInfo = s_LookupIdCache[guid];
						if (sPSiteLookupInfo == null)
						{
							sPSiteLookupInfo = SiteIdLookupFSCache[guid];
							if (sPSiteLookupInfo != null)
							{
								s_LookupIdCache[guid] = sPSiteLookupInfo;
							}
						}
						if (sPSiteLookupInfo != null)
						{
							if (!flag)
							{
								return sPSiteLookupInfo;
							}
							sPAppSiteLookupInfoRequestContainer = SPAppSiteLookupInfoRequestContainer.Create(farm, sPSiteLookupInfo, sPSiteMultiUrlLookupInfo, subscriptionName, requestUri);
							if (sPAppSiteLookupInfoRequestContainer != null)
							{
								SetAppRequestState(HttpContext.Current);
								return sPAppSiteLookupInfoRequestContainer;
							}
							ClearLookupIdCacheEntry(guid);
							sPSiteLookupInfo = null;
						}
					}
				}
			}
		}
		if (guid == Guid.Empty || sPSiteLookupInfo == null)
		{
			if (flag)
			{
				ULS.SendTraceTag(6624738u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "LookupHostHeaderSite: Using site lookup provider {0} for app lookup string {1} for request Uri {2}.", (farm == null || farm.ConfigurationDatabase == null || farm.ConfigurationDatabase.SiteLookupProvider == null) ? null : farm.ConfigurationDatabase.SiteLookupProvider, text2, requestUri.ToString());
				sPSiteMultiUrlLookupInfo = farm.ConfigurationDatabase.LookupAppSiteDomainPrefixSiteIdAndZone(appSiteDomainPrefix, scheme);
				if (sPSiteMultiUrlLookupInfo != null)
				{
					guid = sPSiteMultiUrlLookupInfo.SiteId;
					if (Guid.Empty != guid)
					{
						s_HostHeaderLookupCache[text2] = sPSiteMultiUrlLookupInfo;
						if (IsFileSystemCacheEnabled)
						{
							SiteMultiUrlLookupFSCache[text2] = sPSiteMultiUrlLookupInfo;
						}
						ClearLookupIdCacheEntry(guid);
					}
				}
			}
			else
			{
				SPWebService contentService = SPWebService.ContentService;
				if (contentService == null)
				{
					throw new InvalidOperationException();
				}
				if (contentService.RequestRoutingMode == SPRequestRoutingMode.HostHeaderSiteBasedMultiUrl)
				{
					ULS.SendTraceTag(6624739u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "LookupHostHeaderSite: Using site lookup provider {0} for host-header site-based multi-url lookup string {1} for request Uri {2}.", (farm == null || farm.ConfigurationDatabase == null || farm.ConfigurationDatabase.SiteLookupProvider == null || farm.ConfigurationDatabase.SiteLookupProviderMultiUrl == null) ? null : farm.ConfigurationDatabase.SiteLookupProviderMultiUrl, text2, requestUri.ToString());
					sPSiteMultiUrlLookupInfo = farm.ConfigurationDatabase.LookUpHostHeaderSiteIdAndZone(text, scheme);
					if (sPSiteMultiUrlLookupInfo != null)
					{
						guid = sPSiteMultiUrlLookupInfo.SiteId;
						if (Guid.Empty != guid)
						{
							s_HostHeaderLookupCache[text2] = sPSiteMultiUrlLookupInfo;
							if (IsFileSystemCacheEnabled)
							{
								SiteMultiUrlLookupFSCache[text2] = sPSiteMultiUrlLookupInfo;
							}
							ClearLookupIdCacheEntry(guid);
						}
						else
						{
							ULS.SendTraceTag(885845u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Cannot find site lookup info for request Uri {0}.", requestUri.ToString());
						}
					}
				}
				else
				{
					ULS.SendTraceTag(6624768u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "LookupHostHeaderSite: Using site lookup provider {0} for multi-url lookup string {1} for request Uri {2}.", (farm == null || farm.ConfigurationDatabase == null || farm.ConfigurationDatabase.SiteLookupProvider == null || farm.ConfigurationDatabase.SiteLookupProviderMultiUrl == null) ? null : farm.ConfigurationDatabase.SiteLookupProviderMultiUrl, text2, requestUri.ToString());
					sPSiteMultiUrlLookupInfo = farm.ConfigurationDatabase.LookupHostHeaderSiteInfo(text);
					if (sPSiteMultiUrlLookupInfo != null)
					{
						guid = sPSiteMultiUrlLookupInfo.SiteId;
						if (guid != Guid.Empty)
						{
							s_HostHeaderLookupCache[text2] = sPSiteMultiUrlLookupInfo;
							if (IsFileSystemCacheEnabled)
							{
								SiteMultiUrlLookupFSCache[text2] = sPSiteMultiUrlLookupInfo;
							}
							ClearLookupIdCacheEntry(guid);
						}
					}
				}
			}
		}
		if (guid != Guid.Empty)
		{
			sPSiteLookupInfo = LookupById(guid, farm);
			if (sPSiteLookupInfo != null && flag)
			{
				sPAppSiteLookupInfoRequestContainer = SPAppSiteLookupInfoRequestContainer.Create(farm, sPSiteLookupInfo, sPSiteMultiUrlLookupInfo, subscriptionName, requestUri);
			}
		}
		if (sPAppSiteLookupInfoRequestContainer != null)
		{
			SetAppRequestState(HttpContext.Current);
			return sPAppSiteLookupInfoRequestContainer;
		}
		return sPSiteLookupInfo;
	}

	private static void LogSiteMapCacheSize(SPFarm farm)
	{
		if (farm == null)
		{
			return;
		}
		ISet<int> serverDebugFlags = farm.ServerDebugFlags;
		if (!serverDebugFlags.Contains(1000))
		{
			return;
		}
		int num = s_minuteLastLogged;
		if (DateTime.UtcNow.Minute != s_minuteLastLogged && Interlocked.CompareExchange(ref s_minuteLastLogged, DateTime.UtcNow.Minute, num) == num)
		{
			ULS.SendTraceTag(4763904u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Sitemap cache sizes: HostHeader: {0} SiteId: {1}", s_HostHeaderLookupCache.Count, s_LookupIdCache.Count);
		}
		if (IsFileSystemCacheEnabled)
		{
			int num2 = s_hourLastLogged;
			if (DateTime.UtcNow.Hour != s_hourLastLogged && Interlocked.CompareExchange(ref s_hourLastLogged, DateTime.UtcNow.Hour, num2) == num2)
			{
				ULS.SendTraceTag(6304794u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Sitemap file system cache sizes in MB: SiteUrl: {0} SiteId: {1} HostHeader: {1} ", SiteLookupFSCache.CacheSizeInByte / 1048576, SiteIdLookupFSCache.CacheSizeInByte / 1048576, SiteMultiUrlLookupFSCache.CacheSizeInByte / 1048576);
			}
		}
	}

	private static void SetAppRequestState(HttpContext httpContext)
	{
		if (httpContext != null && (httpContext.Request.FilePath.EndsWith(".htm", StringComparison.OrdinalIgnoreCase) || httpContext.Request.FilePath.EndsWith(".html", StringComparison.OrdinalIgnoreCase)))
		{
			httpContext.Items[SPRequestModule.AllowFramingFlag] = true;
		}
	}

	internal static SPUrlZone LookupZoneForAppIsolatedDomainForPathBasedSites(Uri requestUri)
	{
		SPUrlZone sPUrlZone = SPUrlZone.Default;
		if (SPWebService.ContentService != null && SPWebService.ContentService.SupportMultipleAppDomains)
		{
			string host = requestUri.Host;
			int num = host.IndexOf('.');
			if (-1 == num || num + 1 >= host.Length)
			{
				throw new InvalidOperationException();
			}
			if (!SPUtility.IsConfiguredAppDomain(host.Substring(num + 1), requestUri.Port, out var isFarmAppDomain, out var appDomain))
			{
				throw new InvalidOperationException();
			}
			if (isFarmAppDomain)
			{
				return SPUrlZone.Default;
			}
			return appDomain.UrlZone;
		}
		return SPUrlZone.Default;
	}

	public static SPUrlZone LookupZoneForHostHeaderSite(Uri requestUri, SPFarm farm)
	{
		SPWebService contentService = SPWebService.ContentService;
		if (contentService.RequestRoutingMode != SPRequestRoutingMode.HostHeaderSiteBasedMultiUrl && !contentService.SupportMultipleAppDomains)
		{
			return SPUrlZone.Default;
		}
		SPSiteMultiUrlLookupInfo multiUrlLookupInfoForHostHeaderSite = GetMultiUrlLookupInfoForHostHeaderSite(requestUri, farm);
		return multiUrlLookupInfoForHostHeaderSite.Zone;
	}

	public static SPSiteMultiUrlLookupInfo GetMultiUrlLookupInfoForHostHeaderSite(Uri requestUri, SPFarm farm)
	{
		SPSiteMultiUrlLookupInfo sPSiteMultiUrlLookupInfo = null;
		SPHostHeaderSiteUriScheme scheme = SPHostHeaderSiteUri.SchemeFromUri(requestUri);
		bool flag = false;
		string appSiteDomainPrefix = null;
		string text = null;
		string text2 = null;
		text = SPSite.GetHostHeaderLookupKey(requestUri, farm);
		flag = SPUtility.IsAppWebUrl2(requestUri, ref appSiteDomainPrefix);
		text2 = ((!flag) ? GetLookupString(text, scheme) : GetLookupString(appSiteDomainPrefix, scheme));
		sPSiteMultiUrlLookupInfo = s_HostHeaderLookupCache[text2];
		if (sPSiteMultiUrlLookupInfo == null && IsFileSystemCacheEnabled)
		{
			sPSiteMultiUrlLookupInfo = SiteMultiUrlLookupFSCache[text2];
			if (sPSiteMultiUrlLookupInfo != null)
			{
				s_HostHeaderLookupCache[text2] = sPSiteMultiUrlLookupInfo;
			}
		}
		if (sPSiteMultiUrlLookupInfo != null)
		{
			if (SPWebService.ContentService != null && SPWebService.ContentService.SupportMultipleAppDomains && flag && sPSiteMultiUrlLookupInfo.SiteUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				sPSiteMultiUrlLookupInfo.Zone = LookupZoneForAppIsolatedDomainForPathBasedSites(requestUri);
			}
			return sPSiteMultiUrlLookupInfo;
		}
		if (flag)
		{
			sPSiteMultiUrlLookupInfo = farm.ConfigurationDatabase.LookupAppSiteDomainPrefixSiteIdAndZone(appSiteDomainPrefix, scheme);
			if (sPSiteMultiUrlLookupInfo != null && sPSiteMultiUrlLookupInfo.SiteId != Guid.Empty)
			{
				s_HostHeaderLookupCache[text2] = sPSiteMultiUrlLookupInfo;
				if (IsFileSystemCacheEnabled)
				{
					SiteMultiUrlLookupFSCache[text2] = sPSiteMultiUrlLookupInfo;
				}
				ClearLookupIdCacheEntry(sPSiteMultiUrlLookupInfo.SiteId);
				if (SPWebService.ContentService != null && SPWebService.ContentService.SupportMultipleAppDomains && sPSiteMultiUrlLookupInfo.SiteUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					sPSiteMultiUrlLookupInfo.Zone = LookupZoneForAppIsolatedDomainForPathBasedSites(requestUri);
				}
				return sPSiteMultiUrlLookupInfo;
			}
		}
		else
		{
			SPWebService contentService = SPWebService.ContentService;
			if (contentService == null)
			{
				throw new InvalidOperationException();
			}
			if (contentService.RequestRoutingMode == SPRequestRoutingMode.HostHeaderSiteBasedMultiUrl)
			{
				sPSiteMultiUrlLookupInfo = farm.ConfigurationDatabase.LookUpHostHeaderSiteIdAndZone(text, scheme);
				if (sPSiteMultiUrlLookupInfo != null && sPSiteMultiUrlLookupInfo.SiteId != Guid.Empty)
				{
					s_HostHeaderLookupCache[text2] = sPSiteMultiUrlLookupInfo;
					if (IsFileSystemCacheEnabled)
					{
						SiteMultiUrlLookupFSCache[text2] = sPSiteMultiUrlLookupInfo;
					}
					ClearLookupIdCacheEntry(sPSiteMultiUrlLookupInfo.SiteId);
					return sPSiteMultiUrlLookupInfo;
				}
			}
			else
			{
				sPSiteMultiUrlLookupInfo = farm.ConfigurationDatabase.LookupHostHeaderSiteInfo(text);
				if (sPSiteMultiUrlLookupInfo != null && sPSiteMultiUrlLookupInfo.SiteId != Guid.Empty)
				{
					s_HostHeaderLookupCache[text2] = sPSiteMultiUrlLookupInfo;
					if (IsFileSystemCacheEnabled)
					{
						SiteMultiUrlLookupFSCache[text2] = sPSiteMultiUrlLookupInfo;
					}
					ClearLookupIdCacheEntry(sPSiteMultiUrlLookupInfo.SiteId);
					return sPSiteMultiUrlLookupInfo;
				}
			}
		}
		throw new InvalidOperationException();
	}

	public static void ClearLookupCache()
	{
		ULS.SendTraceTag(4763905u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Lookup cache cleared.");
		s_LookupCache.Clear();
	}

	public static bool ClearLookupIdCacheEntry(Guid siteId)
	{
		bool flag = false;
		ULS.SendTraceTag(6678145u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Medium, "Invalidating memory cache for SPSite with ID {0}.", siteId);
		flag = s_LookupIdCache.Invalidate(siteId);
		ULS.SendTraceTag(6678146u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Verbose, "Invalidation result for memory cache for SPSite with ID {0} was {1}.", siteId, flag);
		if (IsFileSystemCacheEnabled)
		{
			ULS.SendTraceTag(6678147u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Medium, "Invalidating file system cache for SPSite with ID {0}.", siteId);
			SiteIdLookupFSCache.Remove(siteId);
		}
		return flag;
	}

	public static bool ClearSiteMultiUrlCacheEntry(string lookupString)
	{
		bool flag = false;
		flag = s_HostHeaderLookupCache.Invalidate(lookupString);
		ULS.SendTraceTag(6907665u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Verbose, "Invalidation result for MEMORY MultiUrl cache for entry {0} was {1}.", lookupString, flag);
		if (IsFileSystemCacheEnabled)
		{
			ULS.SendTraceTag(6907666u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Medium, "Invalidating FILE SYSTEM MultiUrl cache for entry {0}.", lookupString);
			SiteMultiUrlLookupFSCache.Remove(lookupString);
		}
		return flag;
	}

	public static void ClearLookupIdCache()
	{
		ULS.SendTraceTag(4763906u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "LookupId cache cleared.");
		s_LookupIdCache.Clear();
	}

	public static void ClearAllLookupCaches()
	{
		ClearLookupCache();
		ClearLookupIdCache();
	}

	public static void ClearAllCaches()
	{
		ULS.SendTraceTag(4763907u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "All sitemap caches cleared.");
		ClearAllLookupCaches();
		s_HostHeaderLookupCache.Clear();
	}

	public static bool Validate()
	{
		if (s_ClearCachesOnNextAccess)
		{
			s_ClearCachesOnNextAccess = false;
			ClearAllLookupCaches();
		}
		return true;
	}

	internal static void BootstrapFileSystemSiteCache()
	{
	}
}
