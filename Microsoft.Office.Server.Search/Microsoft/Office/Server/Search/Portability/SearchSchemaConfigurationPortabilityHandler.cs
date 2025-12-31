using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Portability.Helpers;
using Microsoft.Office.Server.Search.Portability.SearchConfiguration;

namespace Microsoft.Office.Server.Search.Portability;

internal sealed class SearchSchemaConfigurationPortabilityHandler : Microsoft.Office.Server.Search.Portability.ISearchConfigurationPortabilityHandler, Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfigurationHandler
{
	private readonly Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext;

	public SearchSchemaConfigurationPortabilityHandler(Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext)
	{
		this.searchConfigurationPortabilityContext = searchConfigurationPortabilityContext;
	}

	public void Export(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings outPackage)
	{
		outPackage.SearchSchemaConfigurationSettings = searchConfigurationPortabilityContext.SchemaOperations.ExportSchema(owningScope);
	}

	public void Import(SearchObjectOwner owningScope, Microsoft.Office.Server.Search.Portability.SearchConfigurationSettings package)
	{
		((Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration)package.SearchSchemaConfigurationSettings).Import(searchConfigurationPortabilityContext, owningScope);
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
		return searchConfigurationPortabilityContext.SchemaOperations.ExportSchema(configurationOwner);
	}

	public Type GetConfigurationType()
	{
		return typeof(SearchSchemaConfigurationSettings);
	}
}
