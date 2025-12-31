using System;
using System.Diagnostics;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Diagnostics;
using Microsoft.SharePoint.Portal.Topology;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal;

/// <summary>Provides run-time support for an Office SharePoint Server application.</summary>
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PortalApplication
{
	private const string s_PortalContextCacheKey = "SharePoint:PortalContext";

	private static TopologyCache s_TopologyCache = null;

	private static volatile bool s_IsInitialized = false;

	private static object s_InitializationLock = new object();

	private static readonly TimeSpan DefaultCacheRefreshInterval = new TimeSpan(0, 1, 0);

	private static Timer s_RefreshTimer = null;

	private static int s_RefreshInterval;

	private PortalApplication()
	{
	}

	internal static void Initialize()
	{
		try
		{
			if (s_IsInitialized)
			{
				return;
			}
			lock (s_InitializationLock)
			{
				if (!s_IsInitialized)
				{
					ULS.SendTraceTag(946303026u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Medium, "Initializing portal application domain '{0}'.", AppDomain.CurrentDomain.FriendlyName);
					if (s_TopologyCache == null)
					{
						s_TopologyCache = new TopologyCache(SPFarm.Local);
					}
					else
					{
						ULS.SendTraceTag(946303027u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.High, "Warning: Topology cache already exists during portal application initialization of portal application domain '{0}'.", AppDomain.CurrentDomain.FriendlyName);
					}
					s_RefreshInterval = Convert.ToInt32(DefaultCacheRefreshInterval.TotalMilliseconds);
					s_RefreshTimer = new Timer(RefreshTimerCallback, null, s_RefreshInterval, -1);
					s_IsInitialized = true;
					ULS.SendTraceTag(946303028u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Medium, "Portal application domain '{0}' initialized.", AppDomain.CurrentDomain.FriendlyName);
				}
			}
		}
		catch (Exception e)
		{
			PortalEventLog.WriteEntry(PortalEventID.Runtime_Error_PortalApplicationInitialization, EventLogEntryType.Error, e, StringResourceManager.GetString(LocStringId.Runtime_Error_PortalApplicationInitialization));
			throw;
		}
	}

	/// <summary>Refreshes the Office SharePoint Server run-time cache.</summary>
	public static void Refresh()
	{
		if (!s_IsInitialized)
		{
			Initialize();
		}
		s_TopologyCache.Refresh();
		ULS.SendTraceTag(946303029u, ULSCat.msoulscat_SPS_Runtime, ULSTraceLevel.Verbose, "Portal application domain '{0}' refreshed.", AppDomain.CurrentDomain.FriendlyName);
	}

	private static void RefreshTimerCallback(object state)
	{
		try
		{
			Refresh();
		}
		catch (Exception e)
		{
			PortalEventLog.WriteEntry(PortalEventID.Runtime_Error_TopologyCacheRefresh, EventLogEntryType.Warning, e, StringResourceManager.GetString(LocStringId.Runtime_Error_TopologyCacheRefresh));
		}
		if (s_RefreshTimer != null)
		{
			try
			{
				s_RefreshTimer.Change(s_RefreshInterval, -1);
			}
			catch (Exception e2)
			{
				PortalEventLog.WriteEntry(PortalEventID.Runtime_Error_TopologyCacheTimerReset, EventLogEntryType.Error, e2, StringResourceManager.GetString(LocStringId.Runtime_Error_TopologyCacheTimerReset));
			}
		}
	}

	/// <summary>Gets a reference to a <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object that represents the current application context.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object that represents the current application context.</returns>
	public static PortalContext GetContext()
	{
		return GetContext(HttpContext.Current);
	}

	/// <summary>Gets a reference to a <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object that represents the current application context from the specified HttpContext object.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object that represents the current application context.</returns>
	/// <param name="context">An HttpContext object that represents an application context.</param>
	public static PortalContext GetContext(HttpContext context)
	{
		if (context == null)
		{
			return null;
		}
		if (context.Items == null)
		{
			return null;
		}
		PortalContext portalContext = (PortalContext)context.Items["SharePoint:PortalContext"];
		if (portalContext == null)
		{
			SPSite contextSite = SPControl.GetContextSite(context);
			if (contextSite != null)
			{
				if (!s_IsInitialized)
				{
					Initialize();
				}
				PortalZone zone = (PortalZone)contextSite.Zone;
				portalContext = new PortalContext(s_TopologyCache.FarmContext, contextSite, zone);
				context.Items["SharePoint:PortalContext"] = portalContext;
			}
		}
		return portalContext;
	}

	/// <summary>Gets a reference to a <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object that represents the current application context for the specified portal site.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object that represents the current application context.</returns>
	/// <param name="site">A PortalSite object that represents a portal site.</param>
	public static PortalContext GetContext(PortalSite site)
	{
		return GetContext(site, PortalZone.NoZone);
	}

	/// <summary>Gets a reference to a <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object that represents the current application context for the specified portal site and portal zone.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> that represents the current application context.</returns>
	/// <param name="site">A PortalSite object that represents a portal site.</param>
	/// <param name="zone">A member of the PortalZone enumeration that represents the portal zone.</param>
	public static PortalContext GetContext(PortalSite site, PortalZone zone)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return GetContext(site.ID, zone);
	}

	/// <summary>Gets a reference to a <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object that represents the current application context for the specified GUID.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object that represents the current application context.The following table describes the exception types.Exception TypeConditionInvalidOperationExceptionThe System.Web.HttpContext.Current static property is null.</returns>
	/// <param name="siteId">A globally unique identifier.</param>
	public static PortalContext GetContext(Guid siteId)
	{
		return GetContext(siteId, PortalZone.NoZone);
	}

	/// <summary>Gets a reference to a <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object that represents the current application context for the specified GUID and portal zone.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object that represents the current application context.</returns>
	/// <param name="siteId">A globally unique identifier.</param>
	/// <param name="zone">A member of the PortalZone enumeration that represents the portal zone.</param>
	public static PortalContext GetContext(Guid siteId, PortalZone zone)
	{
		if (Guid.Empty == siteId)
		{
			return null;
		}
		if (!Enum.IsDefined(typeof(PortalZone), zone))
		{
			throw new ArgumentOutOfRangeException("zone");
		}
		if (!s_IsInitialized)
		{
			Initialize();
		}
		using SPSite site = new SPSite(siteId);
		return new PortalContext(s_TopologyCache.FarmContext, site, zone);
	}

	/// <summary>Gets the canonical form of a URL.</summary>
	/// <returns>A string that contains a canonical URL, with the base portion of the URL replaced by an identifier that can be used with the <see cref="M:Microsoft.SharePoint.Portal.PortalApplication.GetMappedUrl(System.String,Microsoft.SharePoint.Portal.Topology.PortalZone)" /> method.</returns>
	/// <param name="url">The URL to be canonicalized.</param>
	public static string GetCanonicalUrl(string url)
	{
		if (!s_IsInitialized)
		{
			Initialize();
		}
		return s_TopologyCache.Farm.AlternateUrlCollections.SerializeUrlForStorage(url);
	}

	/// <summary>Gets the mapped form of a canonical URL.</summary>
	/// <returns>String that contains the mapped form of the specified canonical URL.</returns>
	/// <param name="canonicalUrl">The canonical URL to be mapped.</param>
	/// <param name="zone">Member of the PortalZone enumeration that indicates the portal zone used to map the canonical URL.</param>
	public static string GetMappedUrl(string canonicalUrl, PortalZone zone)
	{
		if (!s_IsInitialized)
		{
			Initialize();
		}
		return s_TopologyCache.Farm.AlternateUrlCollections.DeserializeUrlFromStorage(canonicalUrl, (SPUrlZone)zone);
	}

	[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
	internal static Microsoft.Office.Server.Security.SecurityContext BeginSecurityContext()
	{
		return Microsoft.Office.Server.Security.SecurityContext.RevertToSelf();
	}
}
