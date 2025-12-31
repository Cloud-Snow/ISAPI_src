using System;
using System.Collections.Generic;
using System.Data.Linq;
using System.Linq;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Portability.SearchConfiguration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Portability.Helpers;

internal static class SearchConfigurationPortabilityHelper
{
	internal static IEnumerable<Type> DefaultConfigurationTypes => from searchConfigurationHandler in CreateDefaultConfigurationHandlers(Microsoft.Office.Server.Search.Portability.Helpers.SearchConfigurationPortabilityContext.DummyConfigurationPortabilityContext)
		select searchConfigurationHandler.GetConfigurationType();

	internal static IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler> CreateDefaultConfigurationHandlers(Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext)
	{
		List<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler> list = new List<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler>();
		list.Add(new Microsoft.Office.Server.Search.Portability.SearchSchemaConfigurationPortabilityHandler(searchConfigurationPortabilityContext));
		list.Add(new Microsoft.Office.Server.Search.Portability.SearchRankingModelConfigurationPortabilityHandler(searchConfigurationPortabilityContext));
		list.Add(new Microsoft.Office.Server.Search.Portability.SearchQueryConfigurationPortabilityHandler(searchConfigurationPortabilityContext.ExportImportManager));
		list.Add(new Microsoft.Office.Server.Search.Portability.SearchConfiguration.SearchQuerySuggestionConfigurationHandler(searchConfigurationPortabilityContext));
		list.Add(new Microsoft.Office.Server.Search.Portability.SearchConfiguration.QueryClientTypeMappingConfigurationHandler(searchConfigurationPortabilityContext.QueryClientTpeClientTypeOperations));
		list.Add(new Microsoft.Office.Server.Search.Portability.SearchConfiguration.SearchAuthorityPagesConfigurationHandler(searchConfigurationPortabilityContext.SearchSiteAdministrationServiceApplication));
		list.Add(new Microsoft.Office.Server.Search.Portability.SearchConfiguration.CrawlLogPermissionsConfigurationHandler(searchConfigurationPortabilityContext.SearchAdminServiceApplication));
		return list;
	}

	internal static IEnumerable<Microsoft.Office.Server.Search.Portability.ISearchConfigurationPortabilityHandler> CreateLegacyConfigurationHandlers(Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext)
	{
		List<Microsoft.Office.Server.Search.Portability.ISearchConfigurationPortabilityHandler> list = new List<Microsoft.Office.Server.Search.Portability.ISearchConfigurationPortabilityHandler>();
		list.Add(new Microsoft.Office.Server.Search.Portability.SearchSchemaConfigurationPortabilityHandler(searchConfigurationPortabilityContext));
		list.Add(new Microsoft.Office.Server.Search.Portability.SearchQueryConfigurationPortabilityHandler(searchConfigurationPortabilityContext.ExportImportManager));
		list.Add(new Microsoft.Office.Server.Search.Portability.SearchRankingModelConfigurationPortabilityHandler(searchConfigurationPortabilityContext));
		return list;
	}

	internal static IEnumerable<SearchObjectOwner> GetAllLocallyKnownSearchObjectOwners(IEnumerable<Guid> siteSubscriptionIds, string settingsDbConnectionString)
	{
		HashSet<SearchObjectOwner> hashSet;
		using (DataContext dataContext = new DataContext(settingsDbConnectionString))
		{
			Table<Microsoft.Office.Server.Search.Portability.Helpers.MSSOwners> table = dataContext.GetTable<Microsoft.Office.Server.Search.Portability.Helpers.MSSOwners>();
			IQueryable<SearchObjectOwner> collection = from configurationOwner in table
				where siteSubscriptionIds.Contains(configurationOwner.TenantId.GetValueOrDefault())
				select configurationOwner.CreateSearchObjectOwner();
			hashSet = new HashSet<SearchObjectOwner>(collection);
			Table<MSSSiteCollection> table2 = dataContext.GetTable<MSSSiteCollection>();
			IQueryable<SearchObjectOwner> queryable = from siteSubscriptionSchemaOwner in table2
				where siteSubscriptionIds.Contains(siteSubscriptionSchemaOwner.TenantId)
				select siteSubscriptionSchemaOwner.CreateSearchObjectOwner();
			foreach (SearchObjectOwner item in queryable)
			{
				hashSet.Add(item);
			}
		}
		foreach (Guid siteSubscriptionId in siteSubscriptionIds)
		{
			hashSet.Add(new SearchObjectOwner(Guid.Empty, Guid.Empty, siteSubscriptionId, SearchObjectOwner.LocalSPFarmId));
		}
		return hashSet;
	}

	internal static SPSiteSubscription GetSiteSubscriptionObject(IEnumerable<KeyValuePair<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>>> searchConfiguration)
	{
		return GetSharepointSiteSubscription(searchConfiguration.Single((KeyValuePair<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>> ownerConfigurationPair) => ownerConfigurationPair.Key.Level == SearchObjectLevel.SPSiteSubscription).Key.SPSiteSubscriptionId);
	}

	private static SPSiteSubscription GetSharepointSiteSubscription(Guid siteSubscriptionId)
	{
		return SPFarm.Local.SiteSubscriptions.Single((SPSiteSubscription siteSub) => siteSub.Id.Id == siteSubscriptionId);
	}

	internal static HashSet<SearchObjectOwner> GetAllSearchObjectOwners(SPSiteSubscription siteSubscription)
	{
		HashSet<SearchObjectOwner> hashSet = new HashSet<SearchObjectOwner>();
		SPWeb contextWeb = null;
		foreach (SPSite sharepointSite in siteSubscription.GetSharepointSites())
		{
			SPWeb sPWeb = null;
			foreach (SPWeb sharepointWeb in sharepointSite.GetSharepointWebs())
			{
				hashSet.Add(new SearchObjectOwner(SearchObjectLevel.SPWeb, sharepointWeb));
				if (sharepointWeb.CurrentUser.IsSiteAdmin)
				{
					sPWeb = sharepointWeb;
				}
			}
			hashSet.Add(new SearchObjectOwner(SearchObjectLevel.SPSite, sPWeb));
			if (sharepointSite.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration)
			{
				contextWeb = sPWeb;
			}
		}
		hashSet.Add(new SearchObjectOwner(SearchObjectLevel.SPSiteSubscription, contextWeb));
		return hashSet;
	}

	private static IEnumerable<SPSite> GetSharepointSites(this SPSiteSubscription siteSubscription)
	{
		return siteSubscription.Sites;
	}

	private static IEnumerable<SPWeb> GetSharepointWebs(this SPSite site)
	{
		return site.AllWebs;
	}

	internal static DataContractSerializer CreateXmlSerializer(IEnumerable<Type> configurationTypes)
	{
		return new DataContractSerializer(typeof(Dictionary<SearchObjectOwner, IEnumerable<Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration>>), configurationTypes);
	}
}
