using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SubscriptionSendToConnectionsCache
{
	private const int CachedItemExpirationPolicy = 3;

	private static readonly SPAsyncCache<SPSiteSubscriptionIdentifier, Collection<SPOfficialFileHost>> s_cachedConnections = InitSubscriptionSendToConnectionsCache();

	private static SPAsyncCache<SPSiteSubscriptionIdentifier, Collection<SPOfficialFileHost>> InitSubscriptionSendToConnectionsCache()
	{
		SPAsyncCache<SPSiteSubscriptionIdentifier, Collection<SPOfficialFileHost>> sPAsyncCache = new SPAsyncCache<SPSiteSubscriptionIdentifier, Collection<SPOfficialFileHost>>("SubscriptionSendToConnectionsCache", GetSiteSubscriptionConnections);
		sPAsyncCache.CacheDuration = new TimeSpan(3, 0, 0);
		return sPAsyncCache;
	}

	public static ICollection<SPOfficialFileHost> GetCachedSiteSubscriptionConnections(SPSiteSubscriptionIdentifier siteSubscriptionId)
	{
		bool asynchronous = HttpContext.Current != null;
		if (siteSubscriptionId == SPSiteSubscriptionIdentifier.Default)
		{
			SPServiceContext current = SPServiceContext.Current;
			if (current == null || current.SiteSubscriptionId == Guid.Empty)
			{
				return null;
			}
			return s_cachedConnections.GetValue(current.SiteSubscriptionId, asynchronous);
		}
		return s_cachedConnections.GetValue(siteSubscriptionId, asynchronous);
	}

	public static Collection<SPOfficialFileHost> GetSiteSubscriptionConnections(SPSiteSubscriptionIdentifier currentSiteSubscriptionId)
	{
		Collection<SPOfficialFileHost> result = null;
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(currentSiteSubscriptionId);
		if (settings != null)
		{
			result = (settings.TryGetProperty("vti_OfficialFileHosts", out string value) ? OfficialFile.DeserializeConnections(value) : new Collection<SPOfficialFileHost>());
		}
		return result;
	}
}
