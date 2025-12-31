using System;
using System.Diagnostics;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.lib.OM.Analytics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics.SignalStore;

internal static class SsaProxyWrapperLookup
{
	internal static IContentSignalStoreClient GetSignalApiForWebApplication(Guid webApplicationId)
	{
		SsaProxyResolveMethod ssaProxyResolveMethod = SsaProxyResolveMethod.None;
		Stopwatch stopwatch = Stopwatch.StartNew();
		try
		{
			IAnalyticsServiceApplication analyticsServiceApplication = null;
			try
			{
				analyticsServiceApplication = UsageDataUtils.GetSsaProxyForWebApplication(webApplicationId);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6345751u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "FileUsageDataToSignalStore.GetSignalApiForWebApplication: Caught exception using GetSsaProxyForWebApplication, using fallback: {0}}", ex);
			}
			if (analyticsServiceApplication != null)
			{
				ssaProxyResolveMethod = SsaProxyResolveMethod.WebApplicationId;
				return new ContentSignalStoreClient(analyticsServiceApplication);
			}
			ULS.SendTraceTag(6345752u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "Failed to retrieve ssaProxy using webApplicationId only for webApplicationId {0}", webApplicationId);
			SPSite aSiteForWebApplication = GetASiteForWebApplication(webApplicationId);
			if (aSiteForWebApplication != null)
			{
				SPServiceContext context = SPServiceContext.GetContext(aSiteForWebApplication);
				if (context != null)
				{
					ssaProxyResolveMethod = SsaProxyResolveMethod.SiteId;
					return new ContentSignalStoreClient(GetProxyFromContext(context));
				}
				throw new ArgumentException("Could not look up context for webApplicationId " + webApplicationId);
			}
			throw new ArgumentException("Could not retrieve ssaProxy for webApplicationId " + webApplicationId);
		}
		finally
		{
			ULS.SendTraceTag(6345753u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "FileUsageDataToSignalStore.GetSignalApiForWebApplication: method used: {0}, used {1} seconds", ssaProxyResolveMethod, stopwatch.Elapsed.TotalSeconds);
		}
	}

	private static SPSite GetASiteForWebApplication(Guid webApplicationId)
	{
		SPWebApplication sPWebApplication = SPWebService.ContentService.WebApplications[webApplicationId];
		if (sPWebApplication != null)
		{
			if (sPWebApplication.Id == webApplicationId)
			{
				if (sPWebApplication.Sites.Any())
				{
					return sPWebApplication.Sites[0];
				}
				throw new ArgumentException("No sites found for webApplication with Id " + webApplicationId);
			}
			throw new ArgumentException("SPWebApplication.Id and webApplicationId did not match");
		}
		throw new ArgumentException("Could not retrieve SPWebAapplication for webApplicationId " + webApplicationId);
	}

	private static SearchServiceApplicationProxy GetProxyFromContext(SPServiceContext context)
	{
		SearchServiceApplicationProxy searchServiceApplicationProxy = context.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
		if (searchServiceApplicationProxy != null)
		{
			return searchServiceApplicationProxy;
		}
		throw new ArgumentException("Could not retrieve proxy for site");
	}
}
