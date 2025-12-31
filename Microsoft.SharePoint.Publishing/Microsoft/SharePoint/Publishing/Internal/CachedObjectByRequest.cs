using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Navigation;

namespace Microsoft.SharePoint.Publishing.Internal;

internal abstract class CachedObjectByRequest : ICachedObject, IDisposable, ICacheAble
{
	protected internal Dictionary<PortalSiteMapProvider, PortalSiteMapNode> siteMapNodeCache = new Dictionary<PortalSiteMapProvider, PortalSiteMapNode>();

	protected internal object objectLock = new object();

	public abstract string ParentID { get; }

	public abstract ICachedObject Parent { get; }

	public abstract string Url { get; }

	public abstract Guid UniqueId { get; }

	public abstract Guid ScopeId { get; }

	public abstract string Title { get; }

	public abstract NodeTypes Type { get; }

	public abstract string Description { get; }

	public abstract DateTime LastModifiedDate { get; }

	public abstract string ID { get; }

	public abstract DateTime CreatedDate { get; }

	public virtual string Audience => string.Empty;

	public virtual bool IncludeInGlobalNavigation => true;

	public virtual bool IncludeInCurrentNavigation => true;

	public abstract CachedUserResource TitleResource { get; }

	public long EstimatedSize { get; private set; }

	public string AreaId { get; private set; }

	public Guid WebId { get; private set; }

	public ICachedObjectFactory ObjectFactory { get; private set; }

	internal CachedObjectByRequest(ICachedObjectFactory factory, SPWeb web)
	{
		ObjectFactory = factory;
		AreaId = CachedAreaUtils.GetAreaId(web);
		WebId = web.ID;
	}

	public abstract void Dispose();

	public abstract PortalSiteMapNode CreateSiteMapNode(PortalSiteMapProvider provider, PortalWebSiteMapNode webNode);

	public virtual bool UserHasRights(SPWeb contextWeb, SPBasePermissions permMask = SPBasePermissions.ViewListItems)
	{
		return ObjectFactory.CacheManager.AclCache?.UserHasRights(ScopeId, permMask, contextWeb) ?? false;
	}

	public SPBasePermissions GetEffectivePermissions(SPWeb contextWeb)
	{
		return ObjectFactory.CacheManager.AclCache?.GetEffectivePermissions(ScopeId, contextWeb) ?? SPBasePermissions.EmptyMask;
	}

	public PortalSiteMapNode GetNavigationNode(PortalSiteMapProvider provider, PortalWebSiteMapNode webNode = null, bool useCache = true)
	{
		PortalSiteMapNode value = null;
		if (useCache)
		{
			try
			{
				if (!siteMapNodeCache.TryGetValue(provider, out value))
				{
					lock (objectLock)
					{
						if (!siteMapNodeCache.TryGetValue(provider, out value))
						{
							value = CreateSiteMapNode(provider, webNode);
							siteMapNodeCache[provider] = value;
						}
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6369498u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Something went wrong trying to fetch/create a PortalSiteMapNode for ICachedObject at {0}. Error: {1}", Url, ex.Message);
				throw;
			}
		}
		else
		{
			value = CreateSiteMapNode(provider, webNode);
		}
		return value;
	}

	public void AdjustEstimatedSize(object value)
	{
	}

	public void AdjustEstimatedSize(long change, bool updateCacheTotal)
	{
	}

	public CacheReference GetCacheReference()
	{
		return new CacheReference(this, ObjectFactory);
	}
}
