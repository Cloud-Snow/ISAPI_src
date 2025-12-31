using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>The runtime service context.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPServiceContext
{
	internal const string ServiceContextCacheKey = "Microsoft.SharePoint.SPServiceContext";

	private SPServiceApplicationProxyGroup m_ProxyGroup;

	private Guid m_SiteSubscriptionId;

	private Guid m_CorrelationId;

	/// <summary>Gets the service context for the application that is currently running.</summary>
	/// <returns>A  <see cref="T:Microsoft.SharePoint.SPServiceContext" /> that is the current service context.</returns>
	public static SPServiceContext Current
	{
		get
		{
			SPServiceContext sPServiceContext = null;
			SPServiceContextScope currentScope = SPServiceContextScope.CurrentScope;
			if (currentScope != null)
			{
				return currentScope.Context;
			}
			return GetContext(HttpContext.Current);
		}
	}

	internal static SPServiceContext CachedContext
	{
		get
		{
			SPServiceContext sPServiceContext = null;
			SPServiceContextScope currentScope = SPServiceContextScope.CurrentScope;
			if (currentScope != null)
			{
				return currentScope.Context;
			}
			return GetCachedContext(HttpContext.Current);
		}
	}

	/// <summary>Gets the site subscription id for this service context.</summary>
	/// <returns>A <see cref="T:System.Guid" /> that uniquely identifies the site subscription.</returns>
	public SPSiteSubscriptionIdentifier SiteSubscriptionId => new SPSiteSubscriptionIdentifier(m_SiteSubscriptionId);

	internal Guid CorrelationId => m_CorrelationId;

	private SPServiceContext(SPServiceApplicationProxyGroup proxyGroup, Guid siteSubscriptionId)
	{
		if (null == proxyGroup)
		{
			throw new ArgumentNullException("proxyGroup");
		}
		m_ProxyGroup = proxyGroup;
		m_SiteSubscriptionId = siteSubscriptionId;
		m_CorrelationId = ULS.CorrelationGet();
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPServiceContext" />.</returns>
	/// <param name="httpContext"></param>
	public static SPServiceContext GetContext(HttpContext httpContext)
	{
		SPServiceContext sPServiceContext = GetCachedContext(httpContext);
		if (null == sPServiceContext)
		{
			using (SPSite site = SPControl.SPSiteFromHttpContextOrProxyContextNoCache(httpContext))
			{
				sPServiceContext = GetContext(site);
			}
			if (null != sPServiceContext)
			{
				if (httpContext != null && httpContext.Items != null)
				{
					httpContext.Items["Microsoft.SharePoint.SPServiceContext"] = sPServiceContext;
				}
				else if (HttpContext.Current == null)
				{
					SPThreadContext.Set("Microsoft.SharePoint.SPServiceContext", sPServiceContext);
				}
			}
		}
		return sPServiceContext;
	}

	private static SPServiceContext GetCachedContext(HttpContext httpContext)
	{
		SPServiceContext result = null;
		if (httpContext != null && httpContext.Items != null)
		{
			result = (SPServiceContext)httpContext.Items["Microsoft.SharePoint.SPServiceContext"];
		}
		else if (HttpContext.Current == null)
		{
			result = (SPServiceContext)SPThreadContext.Get("Microsoft.SharePoint.SPServiceContext");
		}
		return result;
	}

	/// <summary>Gets the service context for the specified <see cref="T:Microsoft.SharePoint.SPSite" /> object.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPServiceContext" /> for the specified site.</returns>
	/// <param name="site">Specifies the site from which to get the service context.</param>
	public static SPServiceContext GetContext(SPSite site)
	{
		if (site == null)
		{
			return null;
		}
		SPServiceApplicationProxyGroup proxyGroup = GetProxyGroup(site.WebApplication);
		if (null == proxyGroup)
		{
			return null;
		}
		Guid siteSubscriptionId = Guid.Empty;
		SPSiteSubscription siteSubscription = site.SiteSubscription;
		if (siteSubscription != null)
		{
			siteSubscriptionId = siteSubscription.Id;
		}
		return new SPServiceContext(proxyGroup, siteSubscriptionId);
	}

	public static SPServiceContext GetContext(SPServiceApplicationProxyGroup serviceApplicationProxyGroup, SPSiteSubscriptionIdentifier siteSubscriptionId)
	{
		if (null == serviceApplicationProxyGroup)
		{
			return null;
		}
		return new SPServiceContext(serviceApplicationProxyGroup, siteSubscriptionId);
	}

	internal static SPServiceContext GetContext(SPSiteAdministration siteAdministration)
	{
		if (siteAdministration == null)
		{
			return null;
		}
		SPServiceApplicationProxyGroup proxyGroup = GetProxyGroup(siteAdministration.WebApplication);
		if (null == proxyGroup)
		{
			return null;
		}
		Guid siteSubscriptionId = Guid.Empty;
		SPSiteSubscription siteSubscription = siteAdministration.SiteSubscription;
		if (siteSubscription != null)
		{
			siteSubscriptionId = siteSubscription.Id;
		}
		return new SPServiceContext(proxyGroup, siteSubscriptionId);
	}

	private static SPServiceApplicationProxyGroup GetProxyGroup(SPWebApplication webApplication)
	{
		SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup = null;
		if (null != webApplication)
		{
			sPServiceApplicationProxyGroup = webApplication.ServiceApplicationProxyGroup;
			if (null == sPServiceApplicationProxyGroup)
			{
				sPServiceApplicationProxyGroup = SPServiceApplicationProxyGroup.GetDefault(webApplication.Farm);
			}
		}
		return sPServiceApplicationProxyGroup;
	}

	/// <summary>Returns an enumerator that can be used to iterate over the service application proxies of the specified type.</summary>
	/// <returns>An <see cref="T:System.Collections.Generic.IEnumerable" /> of type <see cref="T:Microsoft.SharePoint.Administration.SPServiceApplicationProxy" /> that can be used to iterate through the service application proxies.<see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	/// <param name="serviceApplicationProxyType">The type that specifies which service application proxies to return.</param>
	public IEnumerable<SPServiceApplicationProxy> GetProxies(Type serviceApplicationProxyType)
	{
		if (null == serviceApplicationProxyType)
		{
			throw new ArgumentNullException("serviceApplicationProxyType");
		}
		return m_ProxyGroup.LookupProxies(serviceApplicationProxyType);
	}

	/// <summary>Returns the default service application proxy for the specified type that is in the proxy cache.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.SPServiceApplicationProxy" /> that is the default service application proxy for the specified type.</returns>
	/// <param name="serviceApplicationProxyType">The type that specifies which default service application proxy to return.</param>
	public SPServiceApplicationProxy GetDefaultProxy(Type serviceApplicationProxyType)
	{
		if (null == serviceApplicationProxyType)
		{
			throw new ArgumentNullException("serviceApplicationProxyType");
		}
		return m_ProxyGroup.LookupDefaultProxy(serviceApplicationProxyType);
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="obj"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool Equals(object obj)
	{
		return Equals(obj as SPServiceContext);
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="serviceContext"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public bool Equals(SPServiceContext serviceContext)
	{
		if (!object.ReferenceEquals(this, serviceContext))
		{
			if ((object)serviceContext != null)
			{
				if (m_ProxyGroup == serviceContext.m_ProxyGroup)
				{
					return m_SiteSubscriptionId == serviceContext.m_SiteSubscriptionId;
				}
				return false;
			}
			return false;
		}
		return true;
	}

	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int GetHashCode()
	{
		return m_ProxyGroup.GetHashCode() ^ m_SiteSubscriptionId.GetHashCode();
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="serviceContextA"></param>
	/// <param name="serviceContextB"></param>
	public static bool operator ==(SPServiceContext serviceContextA, SPServiceContext serviceContextB)
	{
		if (!object.ReferenceEquals(serviceContextA, serviceContextB))
		{
			if ((object)serviceContextA != null && (object)serviceContextB != null)
			{
				return serviceContextA.Equals(serviceContextB);
			}
			return false;
		}
		return true;
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="serviceContextA"></param>
	/// <param name="serviceContextB"></param>
	public static bool operator !=(SPServiceContext serviceContextA, SPServiceContext serviceContextB)
	{
		return !(serviceContextA == serviceContextB);
	}
}
