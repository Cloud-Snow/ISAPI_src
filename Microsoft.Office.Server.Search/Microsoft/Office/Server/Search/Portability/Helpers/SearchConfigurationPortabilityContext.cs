using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;

namespace Microsoft.Office.Server.Search.Portability.Helpers;

internal sealed class SearchConfigurationPortabilityContext : Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext
{
	internal static readonly Microsoft.Office.Server.Search.Portability.Helpers.SearchConfigurationPortabilityContext DummyConfigurationPortabilityContext = new Microsoft.Office.Server.Search.Portability.Helpers.SearchConfigurationPortabilityContext();

	private readonly Microsoft.Office.Server.Search.Portability.SearchConfigurationWarnings searchConfigurationWarnings = new Microsoft.Office.Server.Search.Portability.SearchConfigurationWarnings();

	public ISchemaOperations SchemaOperations { get; private set; }

	public IQueryClientTypeOperations QueryClientTpeClientTypeOperations { get; private set; }

	public ExportImportManager ExportImportManager { get; private set; }

	public ISearchSiteAdministrationServiceApplication SearchSiteAdministrationServiceApplication { get; private set; }

	public ISearchAdminServiceApplication SearchAdminServiceApplication { get; private set; }

	public Microsoft.Office.Server.Search.Administration.RankingManagerFactory RankingManagerFactory { get; private set; }

	public Microsoft.Office.Server.Search.Portability.SearchConfigurationWarnings SearchConfigurationWarnings => searchConfigurationWarnings;

	public bool ApplySpoRestrictions { get; private set; }

	public bool IsRemote { get; private set; }

	private SearchConfigurationPortabilityContext()
	{
	}

	public SearchConfigurationPortabilityContext(SearchServiceApplication searchServiceApplication, bool applySpoRestrictions)
	{
		SchemaOperations = searchServiceApplication;
		QueryClientTpeClientTypeOperations = searchServiceApplication;
		RankingManagerFactory = new Microsoft.Office.Server.Search.Administration.RankingManagerFactory(searchServiceApplication);
		ExportImportManager = new ExportImportManager(searchServiceApplication);
		SearchSiteAdministrationServiceApplication = searchServiceApplication;
		SearchAdminServiceApplication = searchServiceApplication;
		ApplySpoRestrictions = applySpoRestrictions;
		IsRemote = false;
	}

	public SearchConfigurationPortabilityContext(SearchServiceApplicationProxy searchServiceApplicationProxy, bool applySpoRestrictions)
	{
		SchemaOperations = searchServiceApplicationProxy;
		QueryClientTpeClientTypeOperations = searchServiceApplicationProxy;
		RankingManagerFactory = new Microsoft.Office.Server.Search.Administration.RankingManagerFactory(searchServiceApplicationProxy);
		ExportImportManager = new ExportImportManager(searchServiceApplicationProxy);
		SearchSiteAdministrationServiceApplication = searchServiceApplicationProxy;
		SearchAdminServiceApplication = searchServiceApplicationProxy;
		ApplySpoRestrictions = applySpoRestrictions;
		IsRemote = true;
	}
}
