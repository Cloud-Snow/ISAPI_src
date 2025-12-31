using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Portability.SearchConfiguration;
using Microsoft.Office.Server.Search.Query;

namespace Microsoft.Office.Server.Search.Portability;

internal sealed class SearchQueryConfigurationPortabilityHandler : Microsoft.Office.Server.Search.Portability.ISearchConfigurationPortabilityHandler, Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler
{
	private readonly ISearchQueryConfigurationPortabilityHandler exportImportManager;

	public SearchQueryConfigurationPortabilityHandler(ExportImportManager exportImportManager)
	{
		this.exportImportManager = exportImportManager;
	}

	public void Export(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings outPackage)
	{
		SearchQueryConfigurationSettings item = ExportDataFromExportManager(owningScope);
		List<SearchQueryConfigurationSettings> list = new List<SearchQueryConfigurationSettings>();
		list.Add(item);
		List<SearchQueryConfigurationSettings> searchQueryConfigurationSettings = list;
		outPackage.SearchQueryConfigurationSettings = searchQueryConfigurationSettings;
	}

	private SearchQueryConfigurationSettings ExportDataFromExportManager(SearchObjectOwner owningScope)
	{
		exportImportManager.ExportQueryConfiguration(owningScope, out var outPackage);
		return outPackage;
	}

	public void Import(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings package)
	{
		foreach (SearchQueryConfigurationSettings searchQueryConfigurationSetting in package.SearchQueryConfigurationSettings)
		{
			searchQueryConfigurationSetting.Import(exportImportManager, owningScope);
		}
	}

	public void Delete(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings package)
	{
		foreach (SearchQueryConfigurationSettings searchQueryConfigurationSetting in package.SearchQueryConfigurationSettings)
		{
			exportImportManager.DeleteQueryConfiguration(searchQueryConfigurationSetting.DeployToParent ? GetParentScope(owningScope) : owningScope, searchQueryConfigurationSetting);
		}
	}

	public void Import(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings package, Dictionary<string, string> tokens)
	{
		foreach (SearchQueryConfigurationSettings searchQueryConfigurationSetting in package.SearchQueryConfigurationSettings)
		{
			exportImportManager.ImportQueryConfiguration(searchQueryConfigurationSetting.DeployToParent ? GetParentScope(owningScope) : owningScope, searchQueryConfigurationSetting, tokens);
		}
	}

	private SearchObjectOwner GetParentScope(SearchObjectOwner owningScope)
	{
		if (owningScope.Level == SearchObjectLevel.SPWeb)
		{
			return new SearchObjectOwner(Guid.Empty, owningScope.SPSiteId, owningScope.SPSiteSubscriptionId, owningScope.SPFarmId);
		}
		if (owningScope.Level == SearchObjectLevel.SPSite)
		{
			return new SearchObjectOwner(Guid.Empty, Guid.Empty, owningScope.SPSiteSubscriptionId, owningScope.SPFarmId);
		}
		return owningScope;
	}

	public Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration Export(SearchObjectOwner configurationOwner)
	{
		return ExportDataFromExportManager(configurationOwner);
	}

	public Type GetConfigurationType()
	{
		return typeof(SearchQueryConfigurationSettings);
	}
}
