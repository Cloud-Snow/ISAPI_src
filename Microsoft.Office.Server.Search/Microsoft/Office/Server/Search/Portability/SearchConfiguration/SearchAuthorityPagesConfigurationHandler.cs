using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Portability.SearchConfiguration;

internal sealed class SearchAuthorityPagesConfigurationHandler : Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler
{
	private readonly ISearchSiteAdministrationServiceApplication searchSiteAdministrationServiceApplication;

	public SearchAuthorityPagesConfigurationHandler(ISearchSiteAdministrationServiceApplication searchSiteAdministrationServiceApplication)
	{
		this.searchSiteAdministrationServiceApplication = searchSiteAdministrationServiceApplication;
	}

	public Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration Export(SearchObjectOwner configurationOwner)
	{
		Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration result = null;
		if (configurationOwner.Level == SearchObjectLevel.SPSiteSubscription)
		{
			List<AuthorityPage> authorityPages = searchSiteAdministrationServiceApplication.GetAuthorityPages(configurationOwner);
			List<DemotedSite> demotedSites = searchSiteAdministrationServiceApplication.GetDemotedSites(configurationOwner);
			result = new Microsoft.Office.Server.Search.Portability.SearchAuthorityPagesConfiguration(authorityPages, demotedSites);
		}
		return result;
	}

	public Type GetConfigurationType()
	{
		return typeof(Microsoft.Office.Server.Search.Portability.SearchAuthorityPagesConfiguration);
	}
}
