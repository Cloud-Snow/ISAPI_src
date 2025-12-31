using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;

namespace Microsoft.Office.Server.Search.Portability.SearchConfiguration;

internal sealed class CrawlLogPermissionsConfigurationHandler : Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler
{
	private readonly ISearchAdminServiceApplication searchAdminServiceApplication;

	public CrawlLogPermissionsConfigurationHandler(ISearchAdminServiceApplication searchAdminServiceApplication)
	{
		this.searchAdminServiceApplication = searchAdminServiceApplication;
	}

	public Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration Export(SearchObjectOwner configurationOwner)
	{
		Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration result = null;
		if (configurationOwner.Level == SearchObjectLevel.SPSiteSubscription)
		{
			List<string> crawlLogPrincipal = searchAdminServiceApplication.GetCrawlLogPrincipal(configurationOwner.SPSiteSubscriptionId);
			result = new Microsoft.Office.Server.Search.Portability.SearchConfiguration.CrawlLogPermissionsConfiguration(crawlLogPrincipal);
		}
		return result;
	}

	public Type GetConfigurationType()
	{
		return typeof(Microsoft.Office.Server.Search.Portability.SearchConfiguration.CrawlLogPermissionsConfiguration);
	}
}
