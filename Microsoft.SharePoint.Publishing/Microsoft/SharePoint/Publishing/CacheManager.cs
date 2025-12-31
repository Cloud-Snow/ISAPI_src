using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Principal;
using System.Threading;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing;

internal class CacheManager : ICacheManager
{
	private const string DeferCheckForChangesString = "DeferCheckForChanges";

	private const int FlushCacheThreshold = 1000;

	private static ISPReaderWriterLock managersLock = SPReaderWriterLock.Create("CacheManager", ULSCat.msoulscat_CMS_Caching, -1, LockRecursionPolicy.SupportsRecursion);

	private static Dictionary<Guid, CacheManager> managers = new Dictionary<Guid, CacheManager>();

	private static long totalSize;

	private long lastContentModifiedTicks;

	private long lastSecurityModifiedTicks;

	private Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object> rootWebCache;

	private Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object> masterPageGalleryCache;

	private Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object> cacheProfilesCache;

	private MobileCache mobileCache;

	private AclCache aclCache;

	private CachedObjectFactory cachedObjectFactory;

	private Guid siteId;

	private Guid subscriptionId;

	private string siteUrl;

	private Guid cacheProfilesListId;

	private int lastCacheFlushCount;

	private SPChangeToken change;

	private SPUserToken adminToken;

	private SPUserToken superReaderToken;

	private TimeSpan timeoutValue;

	private string localServiceName;

	private string superUserName;

	private static string rootWebTime = "RootWebTime";

	internal Guid RootWebId { get; private set; }

	internal DateTime SuperUsersTokenCreated { get; private set; }

	internal Guid MasterPageGalleryListId { get; private set; }

	public Guid SiteId => siteId;

	public Guid SubscriptionId => subscriptionId;

	public string SiteUrl => siteUrl;

	public SPUserToken AdminToken
	{
		get
		{
			EnsureUserTokens();
			return adminToken;
		}
	}

	public SPUserToken SuperReaderToken
	{
		get
		{
			EnsureUserTokens();
			return superReaderToken;
		}
	}

	private bool DeferCheckForChanges
	{
		get
		{
			bool result = false;
			HttpContext current = HttpContext.Current;
			if (current != null && current.Items.Contains(CheckForChangesDeferredKeyName))
			{
				result = true;
			}
			return result;
		}
		set
		{
			HttpContext current = HttpContext.Current;
			if (current == null)
			{
				ULS.SendTraceTag(6369696u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.High, "Trying to SET DeferCheckForChanges called when HttpContext is null is not supported.");
				throw new InvalidOperationException();
			}
			if (value)
			{
				current.Items[CheckForChangesDeferredKeyName] = true;
				ULS.SendTraceTag(6369697u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "DeferCheckForChanges: Set to TRUE. We will do CheckForChanges later");
			}
			else if (current.Items.Contains(CheckForChangesDeferredKeyName))
			{
				current.Items.Remove(CheckForChangesDeferredKeyName);
				ULS.SendTraceTag(6369698u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "DeferCheckForChanges: Set to FALSE. This means we must have done the check for changes");
			}
		}
	}

	private string CheckForChangesDeferredKeyName => "DeferCheckForChanges" + siteId;

	public ICachedObjectFactory ObjectFactory => cachedObjectFactory;

	public Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object> RootWebItemCache => rootWebCache;

	public DateTime RootWebTime => (DateTime)rootWebCache[rootWebTime];

	public Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object> MasterPageGalleryCache => masterPageGalleryCache;

	public IMobileCache MobileCache
	{
		get
		{
			if (mobileCache == null)
			{
				mobileCache = new MobileCache(this);
			}
			return mobileCache;
		}
	}

	public Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object> CacheProfilesListCache => cacheProfilesCache;

	public IAclCache AclCache => aclCache;

	private CacheManager(SPSite site)
	{
		int maxAllowedQueries = 10;
		using (new SPMonitoredScope("Create CacheManager", 500u, new SPSqlQueryCounter(maxAllowedQueries)))
		{
			siteId = site.ID;
			subscriptionId = CommonUtilities.GetSubscriptionIdForSite(site);
			siteUrl = site.Url;
			rootWebCache = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object>();
			rootWebCache[rootWebTime] = DateTime.Now;
			SuperUsersTokenCreated = CacheSuperUsers.TimeAdminTokenCreated;
			masterPageGalleryCache = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object>();
			cacheProfilesCache = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object>();
			aclCache = new AclCache(site.Url + "(ACL)", this);
			timeoutValue = SPWebService.ContentService.TokenTimeout.Subtract(new TimeSpan(0, 15, 0));
			PopulateSuperStarUsers(this, site, timeoutValue);
			cachedObjectFactory = new CachedObjectFactory(this, CachedAreaUtils.GetAreaId(site.RootWeb));
			RootWebId = site.RootWeb.ID;
			SPWeb sPWeb = cachedObjectFactory.OpenWebFromSuperUserSite(RootWebId);
			try
			{
				SPList list = sPWeb.GetList(SPUrlUtility.CombineUrl(sPWeb.ServerRelativeUrl, "_catalogs/masterpage"));
				MasterPageGalleryListId = list.ID;
			}
			catch (FileNotFoundException)
			{
				MasterPageGalleryListId = Guid.Empty;
				ULS.SendTraceTag(6369688u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Could not find Master Page Gallery for site {0}. This might be because this is a non-publishing site.", site.Url);
			}
			catch (ArgumentException)
			{
				MasterPageGalleryListId = Guid.Empty;
				ULS.SendTraceTag(6369689u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Could not find Master Page Gallery for site {0}. This might be because this is a non-publishing site.", site.Url);
			}
			catch (UnauthorizedAccessException ex3)
			{
				ULS.SendTraceTag(7964750u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "Could not find Master Page Gallery for site {0}. Access denied.", site.Url);
				using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CacheManager-Constructor-GetMasterPageGallery", TaggingUtilities.ReserveTag(7964751u), TaggingUtilities.ReserveTag(7964752u), TaggingUtilities.ReserveTag(7964753u)))
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7964754u), ex3);
				}
				throw;
			}
			try
			{
				SPList list2 = sPWeb.GetList(SPUrlUtility.CombineUrl(sPWeb.ServerRelativeUrl, "Cache Profiles"));
				cacheProfilesListId = list2.ID;
			}
			catch (FileNotFoundException)
			{
				cacheProfilesListId = Guid.Empty;
			}
			catch (ArgumentException)
			{
				cacheProfilesListId = Guid.Empty;
			}
			catch (UnauthorizedAccessException ex6)
			{
				ULS.SendTraceTag(7964755u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "Could not find Cache Profiles for site {0}. Access denied.", site.Url);
				using (SPReliabilityMonitor sPReliabilityMonitor2 = new SPReliabilityMonitor("CacheManager-Constructor-GetCacheProfiles", TaggingUtilities.ReserveTag(7964756u), TaggingUtilities.ReserveTag(7964757u), TaggingUtilities.ReserveTag(7964758u)))
				{
					sPReliabilityMonitor2.UnexpectedFailure(TaggingUtilities.ReserveTag(7964759u), ex6);
				}
				throw;
			}
			SiteCacheSettings siteCacheSettings = SiteCacheSettings.GetSiteCacheSettings(this);
			lastCacheFlushCount = siteCacheSettings.FarmCacheFlushCount;
			cachedObjectFactory.SetMaximumCacheSize(siteCacheSettings.ObjectCacheSize);
			change = site.CurrentChangeToken;
		}
	}

	internal bool HasTimedOut()
	{
		return SuperUsersTokenCreated.Add(timeoutValue) < DateTime.UtcNow;
	}

	private static void PopulateSuperStarUsers(CacheManager manager, SPSite site, TimeSpan timeOutValue)
	{
		bool isSystemAccountUsedAsPortalSuperUser = true;
		bool isClaimsSuperUserFailure = false;
		bool isClaimsSuperReaderFailure = false;
		string configuredSuperUserName = string.Empty;
		string configuredReaderUserName = string.Empty;
		if (CacheSuperUsers.IsInitialized)
		{
			manager.superUserName = CacheSuperUsers.SuperUserName;
			manager.adminToken = CacheSuperUsers.SuperUserToken;
			manager.localServiceName = CacheSuperUsers.SuperReaderName;
			manager.superReaderToken = CacheSuperUsers.SuperReaderToken;
			CacheSuperUsers.TimeOutValue = timeOutValue;
			return;
		}
		CommonUtilities.RunWithElevatedSite(site, allowUnsafeUpdates: true, delegate(SPSite newSite)
		{
			SPWeb rootWeb = newSite.RootWeb;
			rootWeb.AllowUnsafeUpdates = true;
			if (newSite.WebApplication.Properties.ContainsKey("portalsuperuseraccount"))
			{
				string empty = string.Empty;
				configuredSuperUserName = newSite.WebApplication.Properties["portalsuperuseraccount"] as string;
				if (!string.IsNullOrEmpty(configuredSuperUserName))
				{
					try
					{
						empty = CommonUtilities.GetUserNameFromNTUserName(configuredSuperUserName, newSite.WebApplication);
						manager.superUserName = empty;
						manager.adminToken = rootWeb.GetUserToken(manager.superUserName);
						isSystemAccountUsedAsPortalSuperUser = false;
					}
					catch (SPException)
					{
						isClaimsSuperUserFailure = true;
					}
					catch (ArgumentException)
					{
						isClaimsSuperUserFailure = true;
					}
				}
			}
			if (isSystemAccountUsedAsPortalSuperUser)
			{
				manager.UseSystemAsSuperUser(newSite);
			}
			string value = string.Empty;
			if (rootWeb.Site.WebApplication.Properties.ContainsKey("portalsuperreaderaccount"))
			{
				configuredReaderUserName = rootWeb.Site.WebApplication.Properties["portalsuperreaderaccount"] as string;
				try
				{
					value = CommonUtilities.GetUserNameFromNTUserName(configuredReaderUserName, newSite.WebApplication);
				}
				catch (SPException)
				{
					isClaimsSuperReaderFailure = true;
				}
				catch (ArgumentException)
				{
					isClaimsSuperReaderFailure = true;
				}
			}
			if (string.IsNullOrEmpty(value))
			{
				ULS.SendTraceTag(8177358u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "SuperReaderName not retrieved. Falling back to LocalServiceSid.");
				manager.localServiceName = new SecurityIdentifier(WellKnownSidType.LocalServiceSid, null).Translate(typeof(NTAccount)).Value;
			}
			else
			{
				manager.localServiceName = value;
			}
			try
			{
				manager.superReaderToken = rootWeb.GetUserToken(manager.localServiceName);
			}
			catch (SPException)
			{
				ULS.SendTraceTag(6369690u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Monitorable, "Could not get token super reader token.  User is {0}.  No user to default to, throwing exception.", manager.localServiceName);
				throw;
			}
			if (isClaimsSuperUserFailure || isClaimsSuperReaderFailure)
			{
				LogClaimsFailure(configuredSuperUserName, configuredReaderUserName, isClaimsSuperUserFailure, isClaimsSuperReaderFailure);
			}
		});
		if (!CacheSuperUsers.IsInitialized)
		{
			CacheSuperUsers.Initialize(manager.superUserName, manager.adminToken, manager.localServiceName, manager.superReaderToken, timeOutValue, forcedInitialize: false);
		}
	}

	private void EnsureUserTokens()
	{
		if (CacheSuperUsers.IsInitialized && !(subscriptionId == Guid.Empty))
		{
			return;
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite site = new SPSite(siteId);
			PopulateSuperStarUsers(this, site, timeoutValue);
			if (subscriptionId == Guid.Empty)
			{
				subscriptionId = CommonUtilities.GetSubscriptionIdForSite(site);
			}
		});
	}

	private void UseSystemAsSuperUser(SPSite elevatedSite)
	{
		ULS.SendTraceTag(6369691u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Monitorable, "Could not get token super user token, reverting to system account.  User is {0}", superUserName);
		adminToken = elevatedSite.RootWeb.CurrentUser.UserToken;
		LogSuperUserMisconfigured(elevatedSite.RootWeb.CurrentUser.LoginName);
	}

	private static void LogClaimsFailure(string superUserNameToLog, string superReaderNameToLog, bool isClaimsSuperUserFailure, bool isClaimsSuperReaderFailure)
	{
		string text = (isClaimsSuperUserFailure ? string.Format(CultureInfo.InvariantCulture, "portalsuperuseraccount : {0}", new object[1] { superUserNameToLog }) : string.Empty);
		if (isClaimsSuperReaderFailure)
		{
			if (!string.IsNullOrEmpty(text))
			{
				text += " and";
			}
			text += string.Format(CultureInfo.InvariantCulture, "portalsuperreaderaccount : {0}", new object[1] { superReaderNameToLog });
		}
		ULS.SendTraceTag(6369692u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Monitorable, "Could not get tokens for the following account(s) : ", text);
		LogClaimsFailureMessage(text);
	}

	private static void LogSuperUserMisconfigured(string userName)
	{
		ULSEvent.eventCmsObjectCacheSuperUserMisconfigured_s.Send(userName);
	}

	private static void LogClaimsFailureMessage(string userName)
	{
		ULSEvent.eventCmsObjectCacheSuperReaderMisconfigured_s.Send(userName);
	}

	public static ICacheManager TryGetManager(SPSite site)
	{
		CacheManager value = null;
		if (HttpContext.Current != null)
		{
			value = HttpContext.Current.Items["CacheManager" + site.ID] as CacheManager;
		}
		if (value != null && value.HasTimedOut())
		{
			ULS.SendTraceTag(8943201u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "Cache manager has timed out for site: {0}", site.ID);
			value.FlushCache(logFlush: false);
			value = null;
		}
		if (value == null)
		{
			using (managersLock.AcquireUpgradableReaderLock())
			{
				managers.TryGetValue(site.ID, out value);
				if (value != null && !string.IsNullOrEmpty(value.SiteUrl) && !value.SiteUrl.Equals(site.Url, StringComparison.OrdinalIgnoreCase))
				{
					value.FlushCache(logFlush: true);
					value = null;
				}
			}
		}
		return value;
	}

	internal static ICacheManager GetManager(SPSite site, bool useContextSite, bool allowContextSiteOptimization, bool refreshIfNoContext)
	{
		CacheManager value = null;
		bool flag = false;
		if (useContextSite && HttpContext.Current != null)
		{
			value = HttpContext.Current.Items["ContextCacheManager"] as CacheManager;
			site = CacheManagerUtils.SPContext.Site;
		}
		if (value == null && HttpContext.Current != null)
		{
			value = HttpContext.Current.Items["CacheManager" + site.ID.ToString()] as CacheManager;
		}
		if (value == null || value.DeferCheckForChanges)
		{
			if (value == null)
			{
				if (allowContextSiteOptimization && CacheManagerUtils.CurrentSite != null && (useContextSite || CacheManagerUtils.SPContext.Site.ID == site.ID))
				{
					useContextSite = true;
					site = CacheManagerUtils.SPContext.Site;
				}
				using (managersLock.AcquireReaderLock())
				{
					managers.TryGetValue(site.ID, out value);
				}
			}
			if (value != null && value.HasTimedOut())
			{
				ULS.SendTraceTag(8943202u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "Cache manager has timed out for site: {0}", site.ID);
				value.FlushCache(logFlush: false);
				value = null;
			}
			if (value == null)
			{
				value = new CacheManager(site);
				flag = true;
				using (managersLock.AcquireWriterLock())
				{
					managers[site.ID] = value;
				}
			}
			else if ((HttpContext.Current != null && useContextSite) || refreshIfNoContext)
			{
				value.CheckForChanges(site, forceGetChanges: false);
			}
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["CacheManager" + site.ID.ToString()] = value;
				if (useContextSite)
				{
					HttpContext.Current.Items["ContextCacheManager"] = value;
				}
			}
			if (flag && HttpContext.Current != null)
			{
				ICachedArea rootArea = value.ObjectFactory.RootArea;
				ULS.SendTraceTag(6369693u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.VerboseEx, "Creating Cached Root Area in ICacheManager init. Url : '{0}'", rootArea.Url);
			}
		}
		return value;
	}

	public void CheckForChanges(SPSite site, bool forceGetChanges)
	{
		if (CacheManagerUtils.PrivateContextSite.GetPrivateContextSite() != null)
		{
			DeferCheckForChanges = true;
			return;
		}
		long num = lastContentModifiedTicks;
		long num2 = lastSecurityModifiedTicks;
		lastContentModifiedTicks = site.LastContentModifiedDate.Ticks;
		lastSecurityModifiedTicks = site.LastSecurityModifiedDate.Ticks;
		aclCache.UpdateGlobalVersion(lastSecurityModifiedTicks);
		MaintainCachesByUsage();
		if (forceGetChanges || lastContentModifiedTicks > num || lastSecurityModifiedTicks > num2)
		{
			SiteCacheSettings siteCacheSettings = SiteCacheSettings.GetSiteCacheSettings(site);
			if (checked(forceGetChanges || lastContentModifiedTicks > siteCacheSettings.ImportCacheThrashPreventionFactorInTicks + num || lastSecurityModifiedTicks > siteCacheSettings.ImportCacheThrashPreventionFactorInTicks + num2))
			{
				SPSite sPSite = null;
				try
				{
					bool flag = true;
					bool threwException = false;
					SPChangeToken latestToken = null;
					SPChangeCollection sPChangeCollection = null;
					using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
					{
						try
						{
							sPChangeCollection = GetChanges(site, out threwException, out latestToken);
						}
						catch (UnauthorizedAccessException)
						{
							flag = false;
							ULS.SendTraceTag(6369694u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "Current user : {0} does not have rights to run site.GetChanges.", (site.RootWeb.CurrentUser == null) ? "Anonymous" : site.RootWeb.CurrentUser.ToString());
						}
					}
					if (!flag)
					{
						sPSite = ObjectFactory.SuperUserSite;
						sPChangeCollection = GetChanges(sPSite, out threwException, out latestToken);
					}
					change = latestToken;
					if (!threwException && sPChangeCollection.Count < 1000)
					{
						HandleChanges(sPChangeCollection);
						cachedObjectFactory.HandleChanges(sPChangeCollection);
						cachedObjectFactory.SetMaximumCacheSize(siteCacheSettings.ObjectCacheSize);
						aclCache.MaintainCacheByUsage();
						if (lastCacheFlushCount < siteCacheSettings.FarmCacheFlushCount)
						{
							FlushCache(logFlush: true);
						}
					}
					else
					{
						if (sPChangeCollection != null && sPChangeCollection.Count == 1000)
						{
							ULS.SendTraceTag(6369695u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.High, "Too many changes found.  Flushing the cache.");
						}
						FlushCache(logFlush: true);
					}
				}
				finally
				{
					if (sPSite != null)
					{
						CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPSite);
					}
				}
			}
		}
		if (DeferCheckForChanges)
		{
			DeferCheckForChanges = false;
		}
	}

	private SPChangeCollection GetChanges(SPSite site, out bool threwException, out SPChangeToken latestToken)
	{
		latestToken = site.CurrentChangeToken;
		SPChangeCollection result = null;
		try
		{
			SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
			sPChangeQuery.ChangeTokenStart = change;
			sPChangeQuery.ChangeTokenEnd = latestToken;
			sPChangeQuery.FetchLimit = 1000L;
			result = site.GetChanges(sPChangeQuery);
			threwException = false;
		}
		catch (SPException ex)
		{
			threwException = true;
			ULS.SendTraceTag(6369699u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Exception occurred while getting changes. Flushing the cache. Start ChangeToken: '{0}', End ChangeToken : '{1}'. Exception : {2}", (change == null) ? "null" : change.ToString(), latestToken, ex.ToString());
		}
		return result;
	}

	private void HandleChanges(SPChangeCollection changes)
	{
		foreach (SPChange change in changes)
		{
			if (change is SPChangeSite)
			{
				masterPageGalleryCache.Flush();
				rootWebCache.Flush();
				rootWebCache[rootWebTime] = DateTime.Now;
				break;
			}
			if (change is SPChangeItem sPChangeItem)
			{
				if (sPChangeItem.ListId == MasterPageGalleryListId)
				{
					masterPageGalleryCache.Flush();
				}
				if (sPChangeItem.ListId == cacheProfilesListId)
				{
					cacheProfilesCache.Flush();
				}
				if (sPChangeItem.WebId == RootWebId)
				{
					rootWebCache.Flush();
					rootWebCache[rootWebTime] = DateTime.Now;
				}
				if (mobileCache != null)
				{
					mobileCache.FlushCachedMappingsFile(sPChangeItem);
					mobileCache.FlushCachedMobileChannels(sPChangeItem.ListId);
				}
			}
			else if (change is SPChangeList sPChangeList)
			{
				if (sPChangeList.Id == MasterPageGalleryListId)
				{
					masterPageGalleryCache.Flush();
				}
				if (sPChangeList.Id == cacheProfilesListId)
				{
					cacheProfilesCache.Flush();
				}
				if (sPChangeList.WebId == RootWebId)
				{
					rootWebCache.Flush();
					rootWebCache[rootWebTime] = DateTime.Now;
				}
				if (mobileCache != null)
				{
					mobileCache.FlushCachedMobileChannels(sPChangeList);
				}
			}
			else if (change is SPChangeWeb sPChangeWeb)
			{
				if (sPChangeWeb.Id == RootWebId)
				{
					rootWebCache.Flush();
					rootWebCache[rootWebTime] = DateTime.Now;
				}
				if (mobileCache != null)
				{
					mobileCache.FlushCachedMappingsFile(sPChangeWeb);
				}
			}
		}
	}

	public void FlushCache(bool logFlush)
	{
		using (managersLock.AcquireWriterLock())
		{
			ObjectFactory.FlushCache(logFlush);
			managers.Remove(siteId);
		}
		TaxonomyNavigation.FlushSiteFromCacheWithoutSecurityCheck(subscriptionId, siteId);
	}

	private static void MaintainCachesByUsage()
	{
		double num = 1.1;
		double num2 = 0.75;
		checked
		{
			int num3 = managers.Keys.Count * 2;
			if (CacheManagerUtils.MaxCacheSize <= 0 || !((double)totalSize > (double)CacheManagerUtils.MaxCacheSize * num))
			{
				return;
			}
			Stack<DictionaryEntry>[] array = new Stack<DictionaryEntry>[num3];
			AclCache[] array2 = new AclCache[num3];
			ICachedObjectFactory[] array3 = new ICachedObjectFactory[num3];
			int num4 = 0;
			foreach (CacheManager value in managers.Values)
			{
				array3[num4] = ((ICacheManager)value).ObjectFactory;
				if (((ICacheManager)value).ObjectFactory is CachedObjectFactory cachedObjectFactory)
				{
					array[num4] = cachedObjectFactory.GetCacheEntriesSortedByUsage();
					num4++;
				}
				array2[num4] = ((ICacheManager)value).AclCache as AclCache;
				if (array2[num4] != null)
				{
					array[num4] = array2[num4].GetCacheEntriesSortedByUsage();
					num4++;
				}
			}
			long num5 = (long)((double)CacheManagerUtils.MaxCacheSize * num2);
			if (num5 < 1)
			{
				num5 = 1L;
			}
			bool flag = true;
			while (totalSize > num5 && flag)
			{
				flag = false;
				int num6 = -1;
				int num7 = int.MaxValue;
				for (int i = 0; i < num3; i++)
				{
					if (array[i] != null && array[i].Count > 0)
					{
						flag = true;
						int num8 = (int)array[i].Peek().Value;
						if (num8 < num7)
						{
							num7 = num8;
							num6 = i;
						}
					}
				}
				if (flag)
				{
					DictionaryEntry dictionaryEntry = array[num6].Pop();
					if (array2[num6] != null)
					{
						array2[num6].RemoveKey((Guid)dictionaryEntry.Key);
					}
					else if (array3[num6] is CachedObjectFactory cachedObjectFactory2)
					{
						cachedObjectFactory2.RemoveKey((string)dictionaryEntry.Key);
					}
				}
				else
				{
					ULS.SendTraceTag(6369728u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "MaintainCachesByUsage : Empty caches with non-zero caceh size. Flush all the caches.");
					FlushAllCaches();
				}
			}
		}
	}

	internal static void FlushAllCaches()
	{
		ULS.SendTraceTag(6369729u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.High, "FlushAllCaches : Flushing all the caches.");
		int count = managers.Count;
		AclCache[] array = new AclCache[count];
		ICachedObjectFactory[] array2 = new ICachedObjectFactory[count];
		int num = 0;
		foreach (CacheManager value in managers.Values)
		{
			array2[num] = value.ObjectFactory;
			array[num] = value.aclCache;
			num = checked(num + 1);
		}
		if (count > 0)
		{
			ICachedObjectFactory[] array3 = array2;
			foreach (ICachedObjectFactory cachedObjectFactory in array3)
			{
				if (cachedObjectFactory != null && cachedObjectFactory.CacheManager != null)
				{
					ULS.SendTraceTag(6369730u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "FlushAllCaches : Flushing object cache for site id : '{0}'", cachedObjectFactory.CacheManager.SiteId);
					cachedObjectFactory.CacheManager.FlushCache(logFlush: true);
				}
			}
			AclCache[] array4 = array;
			for (int j = 0; j < array4.Length; j++)
			{
				array4[j]?.Flush();
			}
		}
		if (totalSize > 0)
		{
			ULS.SendTraceTag(6369731u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.High, "FlushAllCaches : Even after flushing all caches the totalSize != 0. (CacheManager.totalSize = {0}). Now resetting it to 0", totalSize);
			Interlocked.Exchange(ref totalSize, 0L);
		}
	}

	internal static void AdjustEstimatedCacheSize(long change)
	{
		Interlocked.Add(ref totalSize, change);
	}
}
