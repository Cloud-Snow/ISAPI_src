using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Portability.Helpers;
using Microsoft.Office.Server.Search.Portability.SearchConfiguration;

namespace Microsoft.Office.Server.Search.Portability;

internal sealed class SearchRankingModelConfigurationPortabilityHandler : Microsoft.Office.Server.Search.Portability.ISearchConfigurationPortabilityHandler, Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler
{
	private readonly Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext;

	public SearchRankingModelConfigurationPortabilityHandler(Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext)
	{
		this.searchConfigurationPortabilityContext = searchConfigurationPortabilityContext;
	}

	public void Export(SearchObjectOwner owningScopeSearch, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings outPackage)
	{
		Microsoft.Office.Server.Search.Portability.SearchRankingModelConfigurationSettings searchRankingModelConfigurationSettings = ExportRankingSettings(owningScopeSearch);
		outPackage.SearchRankingModelConfigurationSettings = searchRankingModelConfigurationSettings;
	}

	private Microsoft.Office.Server.Search.Portability.SearchRankingModelConfigurationSettings ExportRankingSettings(SearchObjectOwner owningScopeSearch)
	{
		RankingManager rankingManager = searchConfigurationPortabilityContext.RankingManagerFactory.CreateRankingManager(owningScopeSearch, RankingFilter.Administration);
		List<string> rankingModels = (from RankingModel model in rankingManager.RankingModels
			where !model.IsBuiltIn
			select model.RankingModelXML).ToList();
		return new Microsoft.Office.Server.Search.Portability.SearchRankingModelConfigurationSettings(rankingModels);
	}

	public void Import(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings package)
	{
		package.SearchRankingModelConfigurationSettings.Import(searchConfigurationPortabilityContext, owningScope);
	}

	public void Import(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings package, Dictionary<string, string> tokens)
	{
		Import(owningScope, package);
	}

	public void Delete(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings package)
	{
	}

	public Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration Export(SearchObjectOwner configurationOwner)
	{
		return ExportRankingSettings(configurationOwner);
	}

	public Type GetConfigurationType()
	{
		return typeof(Microsoft.Office.Server.Search.Portability.SearchRankingModelConfigurationSettings);
	}
}
