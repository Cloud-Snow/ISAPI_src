using System;
using System.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Search.Administration;

[ClientCallableType(Name = "DocumentCrawlLog", ServerTypeId = "{5c5cfd42-0712-4c00-ae49-23b33ba34ecc}")]
public class DocumentCrawlLog
{
	private SPSite site;

	private SearchServiceApplicationProxy searchAppProxy;

	private SearchObjectOwner owner;

	private Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker accessChecker;

	[ClientCallable]
	public DocumentCrawlLog(SPSite site)
	{
		if (site.RootWeb == null)
		{
			throw new ArgumentException("site.RootWeb is null.");
		}
		this.site = site;
		searchAppProxy = null;
		SPContext context = SPContext.GetContext(site.RootWeb);
		SearchObjectLevel lowestLevelToUse = SearchObjectLevel.SPWeb;
		if (context.Site != null)
		{
			lowestLevelToUse = SearchObjectLevel.SPSite;
		}
		if (context.SiteSubscription != null)
		{
			lowestLevelToUse = SearchObjectLevel.SPSiteSubscription;
		}
		owner = new SearchObjectOwner(lowestLevelToUse, site.RootWeb);
		accessChecker = new Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker();
	}

	[ClientCallable]
	public DataTable GetCrawledUrls(bool getCountOnly, long maxRows, string queryString, bool isLike, int contentSourceID, int errorLevel, int errorID, DateTime startDateTime, DateTime endDateTime)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		EnsureSearchServiceApplicationProxy();
		Guid value = SPServiceApplicationUtilities.DefaultPartitionId;
		if (site.SiteSubscription != null && site.SiteSubscription.Id != null)
		{
			value = site.SiteSubscription.Id.Id;
		}
		if (site.Zone != SPUrlZone.Default && Uri.TryCreate(queryString, UriKind.Absolute, out var result))
		{
			ULS.SendTraceTag(2491345u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Current zone is [{0}]. Rewriting queryString", site.Zone);
			queryString = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(result, SPUrlZone.Default).AbsoluteUri;
		}
		DataTable crawledUrls = searchAppProxy.GetCrawledUrls(value, getCountOnly, maxRows, queryString, isLike, contentSourceID, errorLevel, errorID, startDateTime, endDateTime);
		if (site.Zone != SPUrlZone.Default)
		{
			ULS.SendTraceTag(2491346u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Current zone is [{0}]. Rewriting result URLs", site.Zone);
			foreach (DataRow row in crawledUrls.Rows)
			{
				string uriString = row[CrawlLog.Strings.FullUrl] as string;
				if (Uri.TryCreate(uriString, UriKind.Absolute, out var result2))
				{
					row[CrawlLog.Strings.FullUrl] = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(result2, site.Zone).AbsoluteUri;
				}
			}
		}
		return crawledUrls;
	}

	private void EnsureSearchServiceApplicationProxy()
	{
		if (searchAppProxy != null)
		{
			return;
		}
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		try
		{
			SPServiceContext context = SPServiceContext.GetContext(site);
			if (context != null)
			{
				searchAppProxy = context.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1360391u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Exception while getting search service application proxy: {0} {1}", ex.Message, ex.StackTrace);
			throw ex;
		}
	}
}
