using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.Publishing;

internal class CachedObjectFactory : ICachedObjectFactory
{
	private Guid siteID;

	private string rootWebUrl;

	private static int factoryIdSeed;

	private static LinkedList<CachedArea> changeList;

	private static Semaphore changeListSemaphore = new Semaphore(0, 100000);

	private static Thread cacheResyncThread;

	private int factoryId;

	private CacheManager cacheManager;

	private Guid rootAreaId = Guid.Empty;

	internal static bool AsyncCacheRefreshEnabled => cacheResyncThread != null;

	internal int FlushCount => objectCache.FlushCount;

	public int FactoryId => factoryId;

	public ICacheManager CacheManager => cacheManager;

	private WssObjectCache objectCache { get; set; }

	internal long ObjectCacheSize
	{
		get
		{
			long result = 0L;
			if (objectCache.EstimatedCacheSize > 0)
			{
				result = objectCache.EstimatedCacheSize;
			}
			return result;
		}
	}

	public ICachedArea RootArea
	{
		get
		{
			ICachedArea cachedArea = null;
			cachedArea = CreateWebFromUrlNoUpperCase(rootWebUrl);
			if (cachedArea != null)
			{
				rootAreaId = cachedArea.WebId;
			}
			return cachedArea;
		}
	}

	public ICachedArea TryGetRootArea => TryGetObject<CachedArea>(rootWebUrl);

	public SPSite SuperReaderSite
	{
		get
		{
			SPSite sPSite = null;
			HttpContext current = HttpContext.Current;
			if (current != null)
			{
				sPSite = SuperSites.GetSuperSite(current, siteID, "SuperReaderSite");
			}
			if (sPSite == null)
			{
				SPSite currentSite = CacheManagerUtils.CurrentSite;
				using (SPSecurity.CreateAppPrincipalSuppressionScope())
				{
					try
					{
						sPSite = ((currentSite == null) ? new SPSite(siteID, cacheManager.SuperReaderToken) : ((!(currentSite.ID == siteID)) ? new SPSite(siteID, currentSite.Zone, cacheManager.SuperReaderToken) : new SPSite(currentSite.Url, cacheManager.SuperReaderToken)));
					}
					catch (InvalidOperationException ex)
					{
						ULS.SendTraceTag(8172252u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "Fetching site with SuperReaderToken failed. Likely to be an issue with SuperReaderToken: {0}", ex.Message);
						using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CacheObjectFactoryManager-SuperReaderSite", TaggingUtilities.ReserveTag(8172253u), TaggingUtilities.ReserveTag(8172254u), TaggingUtilities.ReserveTag(8172255u)))
						{
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8172256u), ex);
						}
						throw;
					}
				}
				if (current != null)
				{
					SuperSites.PutSuperSite(current, sPSite, "SuperReaderSite");
				}
			}
			return sPSite;
		}
	}

	public SPSite ElevatedSite
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	public SPSite SuperUserSite
	{
		get
		{
			SPSite sPSite = null;
			HttpContext current = HttpContext.Current;
			if (current != null)
			{
				sPSite = SuperSites.GetSuperSite(current, siteID, "SuperUserSite");
			}
			if (sPSite == null)
			{
				SPSite currentSite = CacheManagerUtils.CurrentSite;
				using (SPSecurity.CreateAppPrincipalSuppressionScope())
				{
					sPSite = ((currentSite == null) ? new SPSite(siteID, cacheManager.AdminToken) : ((!(currentSite.ID == siteID)) ? new SPSite(siteID, currentSite.Zone, cacheManager.AdminToken) : new SPSite(currentSite.Url, cacheManager.AdminToken)));
				}
				if (current != null)
				{
					SuperSites.PutSuperSite(current, sPSite, "SuperUserSite");
				}
			}
			return sPSite;
		}
	}

	internal static Hashtable SuperReaderSiteWebHashtableForRequest
	{
		get
		{
			Hashtable hashtable;
			if (HttpContext.Current == null)
			{
				hashtable = new Hashtable();
			}
			else
			{
				hashtable = HttpContext.Current.Items["SRWebHashTable"] as Hashtable;
				if (hashtable == null)
				{
					hashtable = new Hashtable();
					HttpContext.Current.Items["SRWebHashTable"] = hashtable;
				}
			}
			return hashtable;
		}
	}

	internal static Hashtable SuperUserSiteWebHashtableForRequest
	{
		get
		{
			Hashtable hashtable;
			if (HttpContext.Current == null)
			{
				hashtable = new Hashtable();
			}
			else
			{
				hashtable = HttpContext.Current.Items["SUWebHashTable"] as Hashtable;
				if (hashtable == null)
				{
					hashtable = new Hashtable();
					HttpContext.Current.Items["SUWebHashTable"] = hashtable;
				}
			}
			return hashtable;
		}
	}

	public CachedObjectFactory(CacheManager manager, string rootWebUrl)
	{
		siteID = manager.SiteId;
		factoryId = checked(factoryIdSeed++);
		objectCache = new WssObjectCache(manager, factoryId);
		objectCache.AlwaysUCaseStrings = true;
		this.rootWebUrl = rootWebUrl;
		cacheManager = manager;
	}

	internal static void EnsureCacheResyncThread()
	{
		if (cacheResyncThread != null)
		{
			return;
		}
		lock (changeListSemaphore)
		{
			if (cacheResyncThread == null)
			{
				changeList = new LinkedList<CachedArea>();
				cacheResyncThread = new Thread(ResyncCache);
				cacheResyncThread.CurrentCulture = Thread.CurrentThread.CurrentCulture;
				cacheResyncThread.CurrentUICulture = Thread.CurrentThread.CurrentUICulture;
				cacheResyncThread.Start();
			}
		}
	}

	private static void ResyncCache()
	{
		SPSafeThread.Execute(delegate
		{
			ResyncCacheImpl();
		});
	}

	private static void ResyncCacheImpl()
	{
		while (true)
		{
			bool flag = changeListSemaphore.WaitOne(5000, exitContext: false);
			ULS.CorrelationStart();
			using (new SPTaskUsageMonitoredScope(null, "CachedObjectFactory ResyncCache Scope"))
			{
				if (flag)
				{
					try
					{
						ReSyncChangedCache();
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6369627u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "ResyncCache : Exception during resync in background thread \"{0}\".", ex.ToString());
					}
				}
			}
			ULS.CorrelationEnd();
		}
	}

	private static void ReSyncChangedCache()
	{
		CachedArea cachedArea = null;
		Thread.Sleep(1000);
		cachedArea = null;
		lock (changeList)
		{
			if (changeList.Count > 0)
			{
				LinkedListNode<CachedArea> last = changeList.Last;
				if (last != null)
				{
					cachedArea = last.Value;
					changeList.RemoveLast();
				}
			}
		}
		if (cachedArea == null)
		{
			return;
		}
		try
		{
			List<ICachedObjectWrapper> newObjects;
			ICachedArea cachedArea2 = cachedArea.CreateRefreshedVersion(out newObjects);
			if (cachedArea2 != null && cachedArea2.ObjectFactory is CachedObjectFactory cachedObjectFactory)
			{
				cachedObjectFactory.objectCache.UpdateCachedWeb(cachedArea2, newObjects, cachedArea.invalidateDependencies);
			}
		}
		catch (Exception ex)
		{
			if (ex is FileNotFoundException ex2)
			{
				ULS.SendTraceTag(6369628u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "The web we are trying to refetch was deleted.", ex2.ToString());
				if (cachedArea.ObjectFactory is CachedObjectFactory cachedObjectFactory2)
				{
					cachedObjectFactory2.objectCache.InvalidateDependencesOnWebInner(cachedArea.UniqueId);
				}
			}
			else
			{
				ULS.SendTraceTag(6369629u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Exception when trying to fetch area in background thread \"{0}\".", ex.ToString());
			}
			if (cachedArea.ObjectFactory is CachedObjectFactory cachedObjectFactory3)
			{
				cachedObjectFactory3.objectCache.InvalidateDependencesOnWebInner(cachedArea.UniqueId);
			}
		}
	}

	internal void RemoveKey(string key)
	{
		objectCache.RemoveKey(key);
	}

	internal static void EnqueueWebResync(CachedArea webToRefetch)
	{
		lock (changeList)
		{
			LinkedListNode<CachedArea> linkedListNode = changeList.Find(webToRefetch);
			if (linkedListNode != null)
			{
				changeList.Remove(linkedListNode);
				changeList.AddFirst(webToRefetch);
			}
			else
			{
				changeList.AddFirst(webToRefetch);
				changeListSemaphore.Release();
			}
		}
	}

	public void ListCacheContents(Stream stream, bool outputCacheSizeOnly)
	{
		objectCache.SerializeCacheContents(stream, outputCacheSizeOnly);
	}

	public void HandleChanges(SPChangeCollection changes)
	{
		objectCache.HandleChanges(changes);
	}

	public void AdjustEstimatedCacheSize(long change)
	{
		objectCache.AdjustEstimatedCacheSize(change);
	}

	internal Stack<DictionaryEntry> GetCacheEntriesSortedByUsage()
	{
		return objectCache.GetCacheEntriesSortedByUsage();
	}

	public IMobileCache CreateMobileCache(SPSite site)
	{
		return null;
	}

	public ICachedListItem CreateObject(SPListItem listItem, ref List<FieldMetaData> fieldInfo)
	{
		ICachedListItem cachedListItem = null;
		ICachedListItem cachedListItem2 = null;
		CachedObjectWrapper cachedObjectWrapper = objectCache[CachedListItemUtils.GetItemId(listItem)];
		if (cachedObjectWrapper != null)
		{
			cachedListItem = cachedObjectWrapper.GetCorrectVersionForUser(listItem.Web) as ICachedListItem;
		}
		if (cachedListItem == null)
		{
			using (new SPMonitoredScope("CachedObjectFactory: Caching ListItem at: " + listItem.Url, 10u))
			{
				if (listItem.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo) && listItem.Level == SPFileLevel.Checkout)
				{
					cachedListItem = CachedListItem.CreateCachedListItem(listItem, null, parentIsWeb: false, this, ref fieldInfo);
					objectCache[cachedListItem.ID] = new CachedObjectWrapper(cachedListItem, cachedListItem);
				}
				else
				{
					if (!listItem.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
					{
						return CreateListItemFromUrl(CachedListItemUtils.GetItemId(listItem), listItem.ParentList.ParentWeb);
					}
					SPWeb sPWeb = null;
					SPListItem sPListItem = null;
					try
					{
						if (listItem.ListItems.List.EnableMinorVersions || listItem.ListItems.List.EnableModeration)
						{
							sPWeb = ((listItem.Level != SPFileLevel.Draft) ? OpenWebFromSuperUserSite(listItem.ListItems.List.Lists.Web.ID) : OpenWebFromSuperReaderSite(listItem.ListItems.List.Lists.Web.ID));
							try
							{
								sPListItem = sPWeb.Lists[listItem.ParentList.ID].GetItemById(listItem.ID);
							}
							catch (ArgumentException)
							{
							}
						}
						cachedListItem = CachedListItem.CreateCachedListItem(listItem, sPListItem, parentIsWeb: false, this, ref fieldInfo);
						if (sPListItem != null)
						{
							cachedListItem2 = CachedListItem.CreateCachedListItem(sPListItem, listItem, parentIsWeb: false, this, ref fieldInfo);
						}
					}
					finally
					{
						if (sPWeb != null)
						{
							CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
							CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPWeb.Site);
						}
					}
					CachedObjectWrapper cachedObjectWrapper2 = null;
					cachedObjectWrapper2 = ((cachedListItem2 == null) ? new CachedObjectWrapper(cachedListItem, cachedListItem) : ((!cachedListItem.IsMajorVersion) ? new CachedObjectWrapper(cachedListItem, cachedListItem2) : new CachedObjectWrapper(cachedListItem2, cachedListItem)));
					objectCache[cachedListItem.ID] = cachedObjectWrapper2;
				}
			}
		}
		return cachedListItem;
	}

	public ICachedPage CreateObject(PublishingPage page)
	{
		if (page == null)
		{
			return null;
		}
		List<FieldMetaData> fieldInfo = null;
		return CreateObject(page.ListItem, ref fieldInfo) as ICachedPage;
	}

	public ICachedPage CreateObject(PublishingPage adminPage, PublishingPage readerPage, ref List<FieldMetaData> fieldInfo)
	{
		if (adminPage == null)
		{
			return null;
		}
		ICachedPage cachedPage = null;
		CachedObjectWrapper cachedObjectWrapper = objectCache[CachedPage.GetPageId(adminPage)];
		if (cachedObjectWrapper != null)
		{
			cachedPage = cachedObjectWrapper.GetCorrectVersionForUser(adminPage.ListItem.Web) as ICachedPage;
		}
		if (cachedPage == null)
		{
			SPListItem altItem = null;
			if (readerPage != null)
			{
				altItem = readerPage.ListItem;
			}
			cachedPage = CachedPage.CreateCachedPage(adminPage, this, ref fieldInfo, altItem);
			if (adminPage.ListItem.Level != SPFileLevel.Checkout)
			{
				ICachedPage altItem2 = null;
				if (readerPage != null && adminPage.ListItem.Level != readerPage.ListItem.Level)
				{
					altItem2 = CachedPage.CreateCachedPage(readerPage, this, ref fieldInfo);
				}
				objectCache[cachedPage.ID] = new CachedObjectWrapper(cachedPage, altItem2);
			}
			else
			{
				objectCache[cachedPage.ID] = new CachedObjectWrapper(cachedPage, cachedPage);
			}
		}
		return cachedPage;
	}

	public CachedObjectWrapper CreateWrappedObject(SPListItem superUserVersion, SPListItem superReaderVersion, ref List<FieldMetaData> fieldInfo)
	{
		if (superUserVersion == null && superReaderVersion == null)
		{
			return null;
		}
		if (superUserVersion == null || superReaderVersion == null)
		{
			string text = null;
			if (superUserVersion == null)
			{
				CreateObject(superReaderVersion, ref fieldInfo);
				text = CachedListItemUtils.GetItemId(superReaderVersion);
			}
			else
			{
				CreateObject(superUserVersion, ref fieldInfo);
				text = CachedListItemUtils.GetItemId(superUserVersion);
			}
			return objectCache[text];
		}
		CachedObjectWrapper cachedObjectWrapper = null;
		string text2 = null;
		if (superUserVersion != null)
		{
			text2 = CachedListItemUtils.GetItemId(superUserVersion);
			if (superReaderVersion != null)
			{
				if (text2 != CachedListItemUtils.GetItemId(superReaderVersion))
				{
					throw new InvalidOperationException();
				}
				if (superUserVersion.ModerationInformation != null && superReaderVersion.ModerationInformation != null && superUserVersion.ModerationInformation.Status == superReaderVersion.ModerationInformation.Status)
				{
					superReaderVersion = null;
				}
			}
		}
		else
		{
			text2 = CachedListItemUtils.GetItemId(superReaderVersion);
		}
		cachedObjectWrapper = objectCache[text2];
		if (cachedObjectWrapper == null)
		{
			ICachedListItem altItem = null;
			ICachedListItem item = null;
			if (superUserVersion != null)
			{
				item = CachedListItem.CreateCachedListItem(superUserVersion, superReaderVersion, parentIsWeb: false, this, ref fieldInfo);
			}
			if (superReaderVersion != null)
			{
				altItem = CachedListItem.CreateCachedListItem(superReaderVersion, superUserVersion, parentIsWeb: false, this, ref fieldInfo);
			}
			cachedObjectWrapper = new CachedObjectWrapper(item, altItem);
			objectCache[cachedObjectWrapper.ID] = cachedObjectWrapper;
		}
		return cachedObjectWrapper;
	}

	public ICachedPageLayout CreateObject(PageLayout pageLayout)
	{
		if (pageLayout == null)
		{
			return null;
		}
		CachedPageLayout cachedPageLayout = null;
		CachedPageLayout cachedPageLayout2 = null;
		CachedObjectWrapper cachedObjectWrapper = objectCache[CachedPageLayoutUtils.GetPageLayoutId(pageLayout)];
		if (cachedObjectWrapper != null)
		{
			cachedPageLayout = cachedObjectWrapper.GetCorrectVersionForUser(pageLayout.ListItem.Web) as CachedPageLayout;
		}
		if (cachedPageLayout == null)
		{
			SPListItem listItem = pageLayout.ListItem;
			if (listItem.Level == SPFileLevel.Checkout)
			{
				cachedPageLayout = CachedPageLayout.CreateCachedPageLayout(pageLayout, this);
				objectCache[cachedPageLayout.ID] = new CachedObjectWrapper(cachedPageLayout, cachedPageLayout);
			}
			else
			{
				SPWeb sPWeb = null;
				SPListItem sPListItem = null;
				PageLayout pageLayout2 = null;
				try
				{
					if (listItem.ListItems.List.EnableMinorVersions || listItem.ListItems.List.EnableModeration)
					{
						sPWeb = ((listItem.Level != SPFileLevel.Draft) ? OpenWebFromSuperUserSite(listItem.ListItems.List.Lists.Web.ID) : OpenWebFromSuperReaderSite(listItem.ListItems.List.Lists.Web.ID));
						try
						{
							sPListItem = sPWeb.Lists[listItem.ParentList.ID].GetItemById(listItem.ID);
						}
						catch (ArgumentException)
						{
						}
						if (sPListItem != null)
						{
							pageLayout2 = new PageLayout(sPListItem);
						}
					}
					cachedPageLayout = CachedPageLayout.CreateCachedPageLayout(pageLayout, sPListItem, this);
					if (pageLayout2 != null)
					{
						cachedPageLayout2 = CachedPageLayout.CreateCachedPageLayout(pageLayout2, pageLayout.ListItem, this);
					}
				}
				finally
				{
					if (sPWeb != null)
					{
						CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
						CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPWeb.Site);
					}
				}
				CachedObjectWrapper cachedObjectWrapper2 = null;
				cachedObjectWrapper2 = ((cachedPageLayout2 == null) ? new CachedObjectWrapper(cachedPageLayout, cachedPageLayout) : ((!cachedPageLayout.IsMajorVersion) ? new CachedObjectWrapper(cachedPageLayout, cachedPageLayout2) : new CachedObjectWrapper(cachedPageLayout2, cachedPageLayout)));
				objectCache[cachedPageLayout.ID] = cachedObjectWrapper2;
			}
		}
		return cachedPageLayout;
	}

	public ICachedArea CreateObject(PublishingWeb area)
	{
		return CreateObject(area, null);
	}

	public ICachedArea CreateObject(PublishingWeb area, string parentUrl)
	{
		if (area == null)
		{
			return null;
		}
		ICachedArea cachedArea = null;
		CachedObjectWrapper cachedObjectWrapper = objectCache[CachedAreaUtils.GetAreaId(area.Web)];
		if (cachedObjectWrapper != null)
		{
			cachedArea = cachedObjectWrapper.AnyVersion as CachedArea;
		}
		if (cachedArea == null)
		{
			using (new SPMonitoredScope("CachedObjectFactory: Caching Web at: " + area.Url, 10u, new SPSqlQueryCounter()))
			{
				cachedArea = CachedArea.CreateCachedArea(area, this, parentUrl);
				objectCache[cachedArea.ID] = new CachedObjectWrapper(cachedArea);
			}
		}
		return cachedArea;
	}

	public T TryGetObject<T>(string url) where T : class, ICachedObject
	{
		if (url == null)
		{
			return null;
		}
		url = CachedObjectFactoryUtils.NormalizeUrl(url);
		CachedObjectWrapper cachedObjectWrapper = objectCache[url];
		if (cachedObjectWrapper != null)
		{
			return cachedObjectWrapper.AnyVersion as T;
		}
		return null;
	}

	public T TryGetObject<T>(Guid id) where T : class, ICachedObject
	{
		throw new NotImplementedException();
	}

	public ICachedObjectWrapper CreateObject(ICachedListItem cachedListItem)
	{
		throw new NotImplementedException();
	}

	public ICachedListItem CreateObject(SPListItem listItem)
	{
		throw new NotImplementedException();
	}

	public T TryGetObject<T>(string url, SPWeb contextWeb) where T : class, ICachedObject
	{
		if (url == null)
		{
			return null;
		}
		url = CachedObjectFactoryUtils.NormalizeUrl(url);
		CachedObjectWrapper cachedObjectWrapper = objectCache[url];
		if (cachedObjectWrapper != null)
		{
			return cachedObjectWrapper.GetCorrectVersionForUser(contextWeb) as T;
		}
		return null;
	}

	public ICachedArea CreateWebFromUrl(string url, Guid webIdHint = default(Guid))
	{
		return CreateWebFromUrlNoUpperCase(url.ToUpperInvariant(), webIdHint, url);
	}

	public CachedArea CreateWebFromUrlNoUpperCase(string url, Guid webIdHint = default(Guid), string urlCaseHint = null)
	{
		CachedArea cachedArea = null;
		CachedObjectWrapper valueDontUpperCase = objectCache.GetValueDontUpperCase(url);
		if (valueDontUpperCase != null)
		{
			cachedArea = valueDontUpperCase.AnyVersion as CachedArea;
		}
		if (cachedArea == null)
		{
			using (new SPMonitoredScope("CachedObjectFactory: Caching Web at: " + url, 10u, new SPSqlQueryCounter()))
			{
				try
				{
					SPWeb sPWeb = null;
					try
					{
						sPWeb = ((!(webIdHint != Guid.Empty)) ? OpenWebFromSuperUserSite((urlCaseHint != null) ? urlCaseHint : url) : OpenWebFromSuperUserSite(webIdHint));
						cachedArea = CachedArea.CreateCachedArea(PublishingWeb.GetPublishingWeb(sPWeb), this, null);
						objectCache[cachedArea.ID] = new CachedObjectWrapper(cachedArea);
					}
					finally
					{
						if (sPWeb != null)
						{
							CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
							CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPWeb.Site);
						}
					}
				}
				catch (SPException)
				{
					cachedArea = null;
				}
			}
		}
		return cachedArea;
	}

	public ICachedArea CreateWebFromWebId(Guid webId)
	{
		string text = objectCache.TryGetAreaIdFromWebId(webId);
		if (text != null)
		{
			return CreateWebFromUrlNoUpperCase(text);
		}
		ICachedArea cachedArea = null;
		using (new SPMonitoredScope("CachedObjectFactory: Caching Web with id: " + webId, 10u, new SPSqlQueryCounter()))
		{
			try
			{
				SPWeb sPWeb = null;
				try
				{
					sPWeb = OpenWebFromSuperUserSite(webId);
					cachedArea = CachedArea.CreateCachedArea(PublishingWeb.GetPublishingWeb(sPWeb), this, null);
					objectCache[cachedArea.ID] = new CachedObjectWrapper(cachedArea);
				}
				finally
				{
					if (sPWeb != null)
					{
						CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
						CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPWeb.Site);
					}
				}
			}
			catch (SPException)
			{
				cachedArea = null;
			}
		}
		return cachedArea;
	}

	public ICachedPage GetPageForCurrentItem()
	{
		ICachedPage cachedPage = TryGetObject<ICachedPage>(CommonUtilities.CurrentUri.PathAndQuery, CacheManagerUtils.SPContext.Web);
		if (cachedPage == null && ConsoleUtilities.ContextualListItem != null)
		{
			cachedPage = CreateObject(PublishingPage.TryGetPublishingPage(ConsoleUtilities.ContextualListItem));
		}
		return cachedPage;
	}

	public ICachedObjectWrapper TryCreateListItemWrapperFromUrl(string url)
	{
		url = CachedObjectFactoryUtils.NormalizeUrl(url);
		return objectCache[url];
	}

	public ICachedPage CreatePageFromUrl(string url, SPWeb contextWeb, Guid webIdHint = default(Guid))
	{
		return CreatePageFromUrlNoUpperCase(url.ToUpperInvariant(), contextWeb, webIdHint);
	}

	public ICachedPage CreatePageFromUrlNoUpperCase(string url, SPWeb contextWeb, Guid webIdHint = default(Guid))
	{
		url = CachedObjectFactoryUtils.NormalizeUrl(url);
		CachedObjectWrapper valueDontUpperCase = objectCache.GetValueDontUpperCase(url);
		ICachedPage cachedPage = null;
		if (valueDontUpperCase != null)
		{
			cachedPage = valueDontUpperCase.GetCorrectVersionForUser(contextWeb) as ICachedPage;
		}
		if (cachedPage == null)
		{
			if (objectCache.ContainsKey(url))
			{
				ULS.SendTraceTag(6369630u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreatePageFromUrlNoUpperCase : key '{0}' exists but it is null'.", url);
				return null;
			}
			using (new SPMonitoredScope("CachedObjectFactory: Caching Page at: " + url, 10u, new SPSqlQueryCounter()))
			{
				List<FieldMetaData> fieldInfo = null;
				SPWeb sPWeb = null;
				SPWeb sPWeb2 = null;
				try
				{
					sPWeb = ((!(webIdHint != Guid.Empty)) ? OpenWebFromSuperUserSite(url) : OpenWebFromSuperUserSite(webIdHint));
					object obj = sPWeb.GetObject(url);
					SPListItem sPListItem = obj as SPListItem;
					SPFile sPFile = obj as SPFile;
					if (sPListItem != null)
					{
						ULS.SendTraceTag(6369631u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreatePageFromUrlNoUpperCase : SPListItem for url '{0}' obtained.", url);
						PublishingPage publishingPage = new PublishingPage(sPListItem);
						if (publishingPage != null)
						{
							ULS.SendTraceTag(6369632u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreatePageFromUrlNoUpperCase : PublishingPage for url '{0}' obtained. Item Level = '{1}'", url, sPListItem.Level);
							SPListItem sPListItem2 = null;
							if (sPListItem.Level != SPFileLevel.Published)
							{
								sPWeb2 = OpenWebFromSuperReaderSite(sPListItem.ListItems.List.Lists.Web.ID);
								try
								{
									sPListItem2 = sPWeb2.Lists[sPListItem.ListItems.List.ID].GetItemById(sPListItem.ID);
								}
								catch (ArgumentException)
								{
									ULS.SendTraceTag(6369633u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreatePageFromUrlNoUpperCase : No super reader item for url '{0}'. ", url);
								}
							}
							ICachedPage item = CachedPage.CreateCachedPage(publishingPage, this, ref fieldInfo, sPListItem2);
							ICachedPage altItem = null;
							if (sPListItem2 != null)
							{
								altItem = CachedPage.CreateCachedPage(PublishingPage.GetPublishingPage(sPListItem2), this, ref fieldInfo, publishingPage.ListItem);
							}
							valueDontUpperCase = new CachedObjectWrapper(item, altItem);
							if (sPListItem.Level != SPFileLevel.Checkout || sPListItem2 != null)
							{
								ULS.SendTraceTag(6369634u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreatePageFromUrlNoUpperCase : Putting item in cache at location'{0}'. ", valueDontUpperCase.ID);
								objectCache[valueDontUpperCase.ID] = valueDontUpperCase;
							}
							cachedPage = valueDontUpperCase.GetCorrectVersionForUser(contextWeb) as ICachedPage;
						}
					}
					else if (sPFile != null)
					{
						ULS.SendTraceTag(6369635u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "CreatePageFromUrlNoUpperCase : This -'{0}'- isn't a list item or a web, so we can't cache it. Putting null value in cache.", url);
						objectCache[url] = null;
					}
				}
				catch (FileNotFoundException)
				{
					cachedPage = null;
					ULS.SendTraceTag(6369664u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "CreatePageFromUrlNoUpperCase failed with FileNotFoundException. Url = '{0}'.", url);
				}
				catch (ArgumentException)
				{
					cachedPage = null;
					ULS.SendTraceTag(6369665u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "CreatePageFromUrlNoUpperCase failed with ArgumentException. Url = '{0}'.", url);
				}
				catch (SPException ex4)
				{
					cachedPage = null;
					ULS.SendTraceTag(6369666u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "CreatePageFromUrlNoUpperCase failed with SPException. Url = '{0}'. Exception : '{1}'", url, ex4.ToString());
				}
				finally
				{
					if (cachedPage == null)
					{
						ULS.SendTraceTag(6369667u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "CreatePageFromUrlNoUpperCase : Retval is null so putting null entry in cache at location '{0}'.", url);
						objectCache[url] = null;
					}
					if (sPWeb != null)
					{
						CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
						CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPWeb.Site);
					}
					if (sPWeb2 != null)
					{
						CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb2);
						CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPWeb2.Site);
					}
				}
			}
		}
		return cachedPage;
	}

	internal ICachedListItem GetCachedListItemFromUrl(string url, SPWeb contextWeb, out CachedObjectWrapper wrapper)
	{
		url = CachedObjectFactoryUtils.NormalizeUrl(url);
		ICachedListItem result = null;
		wrapper = objectCache[url];
		if (wrapper != null)
		{
			result = wrapper.GetCorrectVersionForUser(contextWeb) as ICachedListItem;
		}
		return result;
	}

	public ICachedListItem CreateListItemFromUrl(string url, SPWeb contextWeb, bool enableCheckedOutItem = false)
	{
		ULS.SendTraceTag(6624013u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CachedObjectFactory.CreateListItemFromUrl: Begin CreateListItemFromUrl method execution...");
		url = CachedObjectFactoryUtils.NormalizeUrl(url);
		CachedObjectWrapper wrapper = null;
		ICachedListItem cachedListItem = GetCachedListItemFromUrl(url, contextWeb, out wrapper);
		bool flag = enableCheckedOutItem && ((cachedListItem != null) ? CachedListItem.IsCheckedOutToCurrentUser(cachedListItem) : (SPContext.Current != null && SPContext.Current.FileLevel == SPFileLevel.Checkout && CachedListItem.IsCheckedOutToCurrentUser(SPContext.Current.ListItem)));
		ULS.SendTraceTag(6369668u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreateListItemFromUrl : Parameters url : '{0}', enableCheckedOutItem : '{1}', checkedOutByCurrentUser '{2}' retVal Id = '{3}'.", url, enableCheckedOutItem, flag, (cachedListItem == null) ? "null" : cachedListItem.UniqueId.ToString());
		if (cachedListItem == null || flag)
		{
			SPWeb sPWeb = null;
			SPWeb sPWeb2 = null;
			try
			{
				if (cachedListItem == null && !objectCache.ContainsKey(url) && !flag)
				{
					using (new SPMonitoredScope("CachedObjectFactory: Caching ListItem at: " + url, 10u, new SPSqlQueryCounter()))
					{
						sPWeb = OpenWebFromSuperUserSite(url);
						SPListItem sPListItem = null;
						try
						{
							sPListItem = sPWeb.GetObject(url) as SPListItem;
						}
						catch (FileNotFoundException)
						{
							sPListItem = null;
						}
						if (sPListItem != null)
						{
							ULS.SendTraceTag(6369669u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreateListItemFromUrl : SPListItem for url '{0}' obtained. Level = '{1}'", url, sPListItem.Level);
							SPListItem sPListItem2 = null;
							if (sPListItem.Level != SPFileLevel.Published)
							{
								sPWeb2 = OpenWebFromSuperReaderSite(sPListItem.ListItems.List.Lists.Web.ID);
								try
								{
									sPListItem2 = sPWeb2.Lists[sPListItem.ListItems.List.ID].GetItemById(sPListItem.ID);
								}
								catch (ArgumentException)
								{
									ULS.SendTraceTag(6369670u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreateListItemFromUrl : No super reader item for url '{0}'.", url);
								}
							}
							List<FieldMetaData> fieldInfo = null;
							ICachedListItem item = CachedListItem.CreateCachedListItem(sPListItem, sPListItem2, parentIsWeb: false, this, ref fieldInfo);
							ICachedListItem altItem = null;
							if (sPListItem2 != null)
							{
								altItem = CachedListItem.CreateCachedListItem(sPListItem2, sPListItem, parentIsWeb: false, this, ref fieldInfo);
							}
							wrapper = new CachedObjectWrapper(item, altItem);
							bool requestCacheOnly = sPListItem.Level == SPFileLevel.Checkout && sPListItem2 == null;
							objectCache[wrapper.ID, requestCacheOnly] = wrapper;
							cachedListItem = wrapper.GetCorrectVersionForUser(contextWeb) as ICachedListItem;
						}
						else
						{
							ULS.SendTraceTag(6369671u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "CreateListItemFromUrl :  We couldn't find the item requested. We should actually save this knowledge by putting null value in the cache entry for url : '{0}'. ", url);
							objectCache[url] = null;
						}
					}
				}
				if (enableCheckedOutItem && (flag || cachedListItem == null))
				{
					ULS.SendTraceTag(6369672u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreateListItemFromUrl : In second if condition. url : '{0}', enableCheckedOutItem : '{1}', checkedOutByCurrentUser '{2}' retVal Id = '{3}'.", url, enableCheckedOutItem, flag, (cachedListItem == null) ? "null" : cachedListItem.UniqueId.ToString());
					ICachedListItem cachedListItem2 = null;
					if (HttpContext.Current != null)
					{
						if (HttpContext.Current.Items["CachedObjectWrapper_checkedOutVersion" + url] is ICachedListItem cachedListItem3)
						{
							ULS.SendTraceTag(6369673u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreateListItemFromUrl : We found the checkedout version in HttpContext Item.");
							cachedListItem = cachedListItem3;
						}
						else
						{
							SPListItem sPListItem3 = ConsoleUtilities.ContextualListItem;
							if (sPListItem3 != null)
							{
								string text = CachedObjectFactoryUtils.NormalizeUrl(CommonUtilities.GetServerRelativeUrlForListItem(sPListItem3));
								if (sPListItem3.ID == 0 || string.CompareOrdinal(text, url) != 0)
								{
									ULS.SendTraceTag(6369674u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreateListItemFromUrl : Returning currentItem = null. currentItem.ID = '{0}', currentItemUrl = '{1}', url = '{2}'", sPListItem3.ID, (text == null) ? "null" : text, url);
									sPListItem3 = null;
								}
							}
							if (sPListItem3 == null && contextWeb != null)
							{
								sPListItem3 = contextWeb.GetObject(url) as SPListItem;
							}
							if (sPListItem3 != null)
							{
								List<FieldMetaData> fieldInfo2 = null;
								if (PublishingPage.IsPublishingPage(sPListItem3))
								{
									ULS.SendTraceTag(6369675u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreateListItemFromUrl : currentItem is a publising page hence creating ICachedPage for it.");
									PublishingPage page = new PublishingPage(sPListItem3);
									cachedListItem2 = CachedPage.CreateCachedPage(page, this, ref fieldInfo2);
								}
								else
								{
									ULS.SendTraceTag(6369676u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreateListItemFromUrl : currentItem is not a publising page hence creating a ICachedListItem for it.");
									cachedListItem2 = CachedListItem.CreateCachedListItem(sPListItem3, null, parentIsWeb: false, this, ref fieldInfo2);
								}
								if (CachedListItem.IsCheckedOutToCurrentUser(cachedListItem2))
								{
									ULS.SendTraceTag(6369677u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreateListItemFromUrl : currentItem is checkedOut to current user hence saving that information in HttpContext.");
									HttpContext.Current.Items["CachedObjectWrapper_checkedOutVersion" + url] = cachedListItem2;
									cachedListItem = cachedListItem2;
								}
							}
							else
							{
								ULS.SendTraceTag(6369678u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "CreateListItemFromUrl : currentItem is still null. contextWeb.GetObject returned a null or it was not SPListItem");
							}
						}
					}
				}
			}
			catch (FileNotFoundException)
			{
				cachedListItem = null;
				ULS.SendTraceTag(6369679u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "CreatePageFromUrlNoUpperCase failed with FileNotFoundException. Url = '{0}'.", url);
			}
			catch (ArgumentException)
			{
				cachedListItem = null;
				ULS.SendTraceTag(6369680u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "CreatePageFromUrlNoUpperCase failed with ArgumentException. Url = '{0}'.", url);
			}
			catch (SPException ex5)
			{
				cachedListItem = null;
				ULS.SendTraceTag(6369681u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "CreatePageFromUrlNoUpperCase failed with SPException. Url = '{0}'. Exception : '{1}'", url, ex5.ToString());
			}
			finally
			{
				if (sPWeb != null)
				{
					CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPWeb.Site);
				}
				if (sPWeb2 != null)
				{
					CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb2);
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPWeb2.Site);
				}
			}
		}
		return cachedListItem;
	}

	public ICachedList CreateListFromId(string id)
	{
		ICachedList cachedList = null;
		CachedObjectWrapper cachedObjectWrapper = objectCache[id];
		if (cachedObjectWrapper != null)
		{
			cachedList = cachedObjectWrapper.AnyVersion as ICachedList;
		}
		if (cachedList == null)
		{
			try
			{
				string[] array = id.Split(new string[1] { "|" }, StringSplitOptions.None);
				if (array.Length != 2)
				{
					ULS.SendTraceTag(6369682u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Cannot create ICachedList object. List ID improperly formatted \"{0}\".", id);
					return null;
				}
				string text = array[0];
				if (string.IsNullOrEmpty(text))
				{
					ULS.SendTraceTag(6369683u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Cannot create ICachedList object. List ID improperly formatted \"{0}\".", id);
					return null;
				}
				Guid listIdGuid;
				try
				{
					listIdGuid = new Guid(array[1]);
				}
				catch (FormatException)
				{
					ULS.SendTraceTag(6369684u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Cannot create ICachedList object. List ID improperly formatted \"{0}\". Attempt to convert section part to Guid threw a FormatException.", id);
					return null;
				}
				catch (OverflowException)
				{
					ULS.SendTraceTag(6369685u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Cannot create ICachedList object. List ID improperly formatted \"{0}\". Attempt to convert section part to Guid threw an OverflowException.", id);
					return null;
				}
				ICachedArea cachedArea = CreateWebFromUrl(text);
				if (cachedArea != null)
				{
					cachedList = cachedArea.GetChildListByGuid(listIdGuid);
				}
			}
			catch (SPException)
			{
				cachedList = null;
			}
		}
		return cachedList;
	}

	public ICachedList CreateListFromId(SPList list)
	{
		throw new NotImplementedException();
	}

	public static string GenerateCachedListId(SPList list)
	{
		ULS.ShipAssertTag(6369686u, ULSCat.msoulscat_CMS_Caching, list != null);
		ULS.ShipAssertTag(6369687u, ULSCat.msoulscat_CMS_Caching, list.ParentWeb != null);
		return list.Lists.Web.ServerRelativeUrl + "|" + list.ID.ToString();
	}

	public ICachedObject CreateObjectFromID(string id, NodeTypes type, SPWeb contextWeb)
	{
		CachedObjectWrapper valueDontUpperCase = objectCache.GetValueDontUpperCase(id);
		ICachedObject cachedObject = null;
		if (valueDontUpperCase != null)
		{
			cachedObject = ((!valueDontUpperCase.HasOneVersion && contextWeb != null) ? valueDontUpperCase.GetCorrectVersionForUser(contextWeb) : valueDontUpperCase.AnyVersion);
		}
		if (cachedObject == null)
		{
			switch (type)
			{
			case NodeTypes.Area:
				cachedObject = CreateWebFromUrlNoUpperCase(id);
				break;
			case NodeTypes.Page:
				cachedObject = CreatePageFromUrlNoUpperCase(id, contextWeb);
				break;
			case NodeTypes.ListItem:
				cachedObject = CreateListItemFromUrl(id, contextWeb);
				break;
			}
		}
		return cachedObject;
	}

	public void MaintainCacheByUsage()
	{
		objectCache.MaintainCacheByUsage();
	}

	public void SetMaximumCacheSize(int value)
	{
		if (value < 1)
		{
			value = 1;
		}
		objectCache.MaximumCacheSize = value;
	}

	public void FlushCache(bool logFlush)
	{
		objectCache.Flush(logFlush);
	}

	public void FlushItem(string id)
	{
		objectCache.FlushItem(id);
	}

	internal SPWeb OpenWebFromSuperReaderSite(Guid webId)
	{
		Hashtable superReaderSiteWebHashtableForRequest = SuperReaderSiteWebHashtableForRequest;
		string internalId = GetInternalId(webId);
		SPWeb sPWeb = superReaderSiteWebHashtableForRequest[internalId] as SPWeb;
		if (sPWeb == null)
		{
			sPWeb = (SPWeb)(superReaderSiteWebHashtableForRequest[internalId] = SuperReaderSite.OpenWeb(webId));
		}
		return sPWeb;
	}

	internal SPWeb OpenWebFromSuperReaderSite(string webUrl)
	{
		Hashtable superReaderSiteWebHashtableForRequest = SuperReaderSiteWebHashtableForRequest;
		SPWeb sPWeb = SuperReaderSite.OpenWeb(webUrl, requireExactUrl: false);
		string internalId = GetInternalId(sPWeb.ID);
		if (!superReaderSiteWebHashtableForRequest.ContainsKey(internalId))
		{
			superReaderSiteWebHashtableForRequest[internalId] = sPWeb;
		}
		else
		{
			sPWeb.Close();
			sPWeb = superReaderSiteWebHashtableForRequest[internalId] as SPWeb;
		}
		return sPWeb;
	}

	public SPWeb OpenWebFromSuperUserSite(Guid webId)
	{
		Hashtable superUserSiteWebHashtableForRequest = SuperUserSiteWebHashtableForRequest;
		string internalId = GetInternalId(webId);
		SPWeb sPWeb = superUserSiteWebHashtableForRequest[internalId] as SPWeb;
		if (sPWeb == null)
		{
			if (!(rootAreaId != Guid.Empty) || !(rootAreaId == webId))
			{
				sPWeb = (SPWeb)(superUserSiteWebHashtableForRequest[internalId] = SuperUserSite.OpenWeb(webId));
			}
			else
			{
				sPWeb = SuperUserSite.RootWeb;
				rootAreaId = webId;
			}
		}
		return sPWeb;
	}

	public SPWeb OpenWebFromSuperUserSite(string webUrl)
	{
		SPWeb sPWeb = null;
		Hashtable superUserSiteWebHashtableForRequest = SuperUserSiteWebHashtableForRequest;
		if (string.Compare(webUrl, SuperUserSite.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase) == 0)
		{
			sPWeb = SuperUserSite.RootWeb;
			rootAreaId = sPWeb.ID;
		}
		else
		{
			sPWeb = SuperUserSite.OpenWeb(webUrl, requireExactUrl: false);
			string internalId = GetInternalId(sPWeb.ID);
			if (!superUserSiteWebHashtableForRequest.ContainsKey(internalId))
			{
				superUserSiteWebHashtableForRequest[internalId] = sPWeb;
			}
			else
			{
				sPWeb.Close();
				sPWeb = superUserSiteWebHashtableForRequest[internalId] as SPWeb;
			}
		}
		return sPWeb;
	}

	private string GetInternalId(Guid webId)
	{
		return webId.ToString() + siteID.ToString();
	}

	public ICachedWorkflowTask CreatedCachedWorkflowTask(SPWorkflowTask task)
	{
		return null;
	}
}
