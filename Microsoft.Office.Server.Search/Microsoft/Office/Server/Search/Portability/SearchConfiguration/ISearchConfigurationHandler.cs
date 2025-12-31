using System;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Portability.SearchConfiguration;

internal interface ISearchConfigurationHandler
{
	Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration Export(SearchObjectOwner configurationOwner);

	Type GetConfigurationType();
}
