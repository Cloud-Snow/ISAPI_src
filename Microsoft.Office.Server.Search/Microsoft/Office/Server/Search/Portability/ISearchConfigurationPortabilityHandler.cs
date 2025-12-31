using System.Collections.Generic;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Portability;

internal interface ISearchConfigurationPortabilityHandler
{
	void Export(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings outPackage);

	void Import(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings package);

	void Import(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings package, Dictionary<string, string> tokens);

	void Delete(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings package);
}
