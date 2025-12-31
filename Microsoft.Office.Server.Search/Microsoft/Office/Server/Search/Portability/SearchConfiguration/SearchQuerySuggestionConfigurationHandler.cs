using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Portability.Helpers;

namespace Microsoft.Office.Server.Search.Portability.SearchConfiguration;

internal sealed class SearchQuerySuggestionConfigurationHandler : Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler
{
	private readonly Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext;

	private static readonly IEnumerable<LanguageResourceType> LanguageReosurceTypes = new LanguageResourceType[3]
	{
		LanguageResourceType.QuerySuggestionAlwaysSuggest,
		LanguageResourceType.QuerySuggestionBlockList,
		LanguageResourceType.QuerySuggestionSubstitution
	};

	public SearchQuerySuggestionConfigurationHandler(Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext)
	{
		this.searchConfigurationPortabilityContext = searchConfigurationPortabilityContext;
	}

	public Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration Export(SearchObjectOwner configurationOwner)
	{
		RankingManager rankingManager = searchConfigurationPortabilityContext.RankingManagerFactory.CreateRankingManager(configurationOwner, RankingFilter.Administration);
		List<LanguageResourcePhrase> allLanguagePhrasesForTenant = rankingManager.GetAllLanguagePhrasesForTenant(LanguageReosurceTypes);
		bool isQuerySuggestionsEnabled = searchConfigurationPortabilityContext.SearchSiteAdministrationServiceApplication.IsQuerySuggestionEnabled(configurationOwner);
		return new Microsoft.Office.Server.Search.Portability.SearchConfiguration.SearchQuerySuggestionConfiguration(allLanguagePhrasesForTenant, isQuerySuggestionsEnabled);
	}

	public Type GetConfigurationType()
	{
		return typeof(Microsoft.Office.Server.Search.Portability.SearchConfiguration.SearchQuerySuggestionConfiguration);
	}
}
