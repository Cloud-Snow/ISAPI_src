using System;
using System.Web;

namespace Microsoft.SharePoint.Publishing.Internal;

internal class CacheManagerByRequest : ICacheManager, IDisposable
{
	private const string rootWebTime = "RootWebTime";

	private const string cacheManagerKey = "CahceManagerBR";

	private const string contextManagerKey = "ContextCacheManager";

	private IMobileCache mobileCache;

	private CachedObjectFactoryByRequest objectFactory;

	private Guid? siteId = null;

	private Guid? subscriptionId = null;

	private ThreadSafeCache<string, object> rootWebCache;

	private ThreadSafeCache<string, object> masterPageGalleryCache;

	private ThreadSafeCache<string, object> cacheProfilesCache;

	private IAclCache aclCache;

	private string siteUrl;

	internal SPSite Site { get; private set; }

	public IMobileCache MobileCache
	{
		get
		{
			if (mobileCache == null)
			{
				mobileCache = ObjectFactory.CreateMobileCache(Site);
			}
			return mobileCache;
		}
	}

	public ICachedObjectFactory ObjectFactory
	{
		get
		{
			if (objectFactory == null)
			{
				objectFactory = new CachedObjectFactoryByRequest(this, Site.Url);
			}
			return objectFactory;
		}
	}

	public Guid SiteId
	{
		get
		{
			if (!siteId.HasValue)
			{
				siteId = Site.ID;
			}
			return siteId.Value;
		}
	}

	public ThreadSafeCache<string, object> RootWebItemCache
	{
		get
		{
			if (rootWebCache == null)
			{
				rootWebCache = new ThreadSafeCache<string, object>();
				rootWebCache["RootWebTime"] = DateTime.Now;
			}
			return rootWebCache;
		}
	}

	public ThreadSafeCache<string, object> MasterPageGalleryCache
	{
		get
		{
			if (masterPageGalleryCache == null)
			{
				masterPageGalleryCache = new ThreadSafeCache<string, object>();
			}
			return masterPageGalleryCache;
		}
	}

	public IAclCache AclCache
	{
		get
		{
			if (aclCache == null)
			{
				aclCache = new AclCacheByRequest(this);
			}
			return aclCache;
		}
	}

	public DateTime RootWebTime => (DateTime)RootWebItemCache["RootWebTime"];

	public string SiteUrl
	{
		get
		{
			if (siteUrl == null)
			{
				siteUrl = Site.Url;
			}
			return siteUrl;
		}
	}

	public Guid SubscriptionId
	{
		get
		{
			if (!subscriptionId.HasValue)
			{
				subscriptionId = CommonUtilities.GetSubscriptionIdForSite(Site);
			}
			return subscriptionId.Value;
		}
	}

	public ThreadSafeCache<string, object> CacheProfilesListCache
	{
		get
		{
			if (cacheProfilesCache == null)
			{
				cacheProfilesCache = new ThreadSafeCache<string, object>();
			}
			return cacheProfilesCache;
		}
	}

	public CacheManagerByRequest(SPSite site)
	{
		Site = site;
	}

	public void FlushCache(bool logFlush)
	{
	}

	public void CheckForChanges(SPSite site, bool forceGetChanges)
	{
	}

	public static ICacheManager GetManager(SPSite site)
	{
		ICacheManager cacheManager = null;
		bool flag = false;
		if (HttpContext.Current != null)
		{
			if (site == null)
			{
				cacheManager = HttpContext.Current.Items["ContextCacheManager"] as ICacheManager;
				flag = true;
				site = CacheManagerUtils.SPContext.Site;
			}
			else
			{
				cacheManager = HttpContext.Current.Items["CahceManagerBR" + site.ID] as ICacheManager;
			}
		}
		if (cacheManager == null)
		{
			cacheManager = new CacheManagerByRequest(site);
			if (HttpContext.Current != null)
			{
				if (flag)
				{
					HttpContext.Current.Items["ContextCacheManager"] = cacheManager;
				}
				HttpContext.Current.Items["CahceManagerBR" + site.ID] = cacheManager;
			}
		}
		return cacheManager;
	}

	public void Dispose()
	{
		if (objectFactory != null)
		{
			objectFactory.Dispose();
			objectFactory = null;
		}
	}
}
