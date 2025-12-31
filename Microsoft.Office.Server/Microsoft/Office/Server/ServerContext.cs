using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server;

/// <summary>Provides run-time methods for shared services in Microsoft Office SharePoint Server 2007.</summary>
[Obsolete("ServerContext is obsolete. Use SPServiceContext.", false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ServerContext
{
	private const string ServerContextCacheKey = "Microsoft.Office.ServerContext";

	private SPServiceContext m_ServiceContext;

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.ServerContext" /> instance for the current request.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ServerContext" /> instance.</returns>
	public static ServerContext Current => GetContext(HttpContext.Current);

	/// <summary>Gets the default <see cref="T:Microsoft.Office.Server.ServerContext" /> instance for the local server farm.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ServerContext" /> instance.</returns>
	[Obsolete("ServerContext is obsolete. Use SPServiceContext.", true)]
	public static ServerContext Default
	{
		get
		{
			SPServiceContext context = SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, SPSiteSubscriptionIdentifier.Default);
			return new ServerContext(context);
		}
	}

	internal SPServiceContext ServiceContext => m_ServiceContext;

	/// <summary>Gets the status of the <see cref="T:Microsoft.Office.Server.ServerContext" /> object.</summary>
	/// <returns>An SPObjectStatus value.</returns>
	public SPObjectStatus Status => SPObjectStatus.Online;

	internal bool HasExpired => Licensing.HasExpired;

	private ServerContext(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			ULS.SendTraceTag(896558188u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "Acquired a ServerContext object with a null SPServiceContext reference");
		}
		m_ServiceContext = serviceContext;
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.ServerContext" /> instance for the specified HttpContext.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ServerContext" /> instance.</returns>
	/// <param name="httpContext">A System.Web.HttpContext instance.</param>
	public static ServerContext GetContext(HttpContext httpContext)
	{
		if (httpContext == null)
		{
			return null;
		}
		ServerContext serverContext = (ServerContext)httpContext.Items["Microsoft.Office.ServerContext"];
		if (serverContext == null)
		{
			SPSite contextSite = SPControl.GetContextSite(httpContext);
			if (contextSite != null)
			{
				serverContext = GetContext(contextSite);
			}
		}
		httpContext.Items["Microsoft.Office.ServerContext"] = serverContext;
		return serverContext;
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.ServerContext" /> instance for the specified site.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ServerContext" /> instance.</returns>
	/// <param name="site">A <see cref="T:Microsoft.SharePoint.SPSite" /> object.</param>
	public static ServerContext GetContext(SPSite site)
	{
		if (site == null)
		{
			return null;
		}
		SPWebApplication webApplication = site.WebApplication;
		if (null == webApplication)
		{
			return null;
		}
		return GetContext(SPServiceContext.GetContext(site));
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.ServerContext" /> instance for the specified Web application.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ServerContext" /> instance.</returns>
	/// <param name="webApplication">A <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> object.</param>
	[Obsolete("ServerContext is obsolete. Use SPServiceContext.", true)]
	public static ServerContext GetContext(SPWebApplication webApplication)
	{
		if (null == webApplication)
		{
			return null;
		}
		SPServiceContext context = SPServiceContext.GetContext(webApplication.ServiceApplicationProxyGroup, SPSiteSubscriptionIdentifier.Default);
		return new ServerContext(context);
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.ServerContext" /> instance for the specified Shared Services Provider.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ServerContext" /> object.</returns>
	/// <param name="sharedResourceProviderName">The name of a Shared Resource Provider in the local farm.</param>
	[Obsolete("ServerContext is obsolete. Use SPServiceContext.", true)]
	public static ServerContext GetContext(string sharedResourceProviderName)
	{
		if (sharedResourceProviderName == null)
		{
			return null;
		}
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			return null;
		}
		SPServiceApplicationProxyGroup child = local.GetChild<SPServiceApplicationProxyGroup>(sharedResourceProviderName);
		if (null == child)
		{
			return null;
		}
		SPServiceContext context = SPServiceContext.GetContext(child, SPSiteSubscriptionIdentifier.Default);
		return new ServerContext(context);
	}

	private static ServerContext GetContext(SPServiceContext serviceContext)
	{
		return new ServerContext(serviceContext);
	}
}
