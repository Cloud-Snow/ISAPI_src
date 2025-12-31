using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Portability.Helpers;

namespace Microsoft.Office.Server.Search.Portability.SearchConfiguration;

internal interface ISearchConfiguration
{
	void Import(Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext, SearchObjectOwner configurationOwner);

	bool IsEquivalentConfiguration(Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration other);

	int GetConfigurationEqivalenceConsistentHash();
}
