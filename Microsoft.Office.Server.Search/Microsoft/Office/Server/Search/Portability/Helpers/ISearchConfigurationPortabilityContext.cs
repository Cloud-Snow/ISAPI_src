using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;

namespace Microsoft.Office.Server.Search.Portability.Helpers;

internal interface ISearchConfigurationPortabilityContext
{
	ISchemaOperations SchemaOperations { get; }

	IQueryClientTypeOperations QueryClientTpeClientTypeOperations { get; }

	ExportImportManager ExportImportManager { get; }

	ISearchSiteAdministrationServiceApplication SearchSiteAdministrationServiceApplication { get; }

	ISearchAdminServiceApplication SearchAdminServiceApplication { get; }

	Microsoft.Office.Server.Search.Administration.RankingManagerFactory RankingManagerFactory { get; }

	Microsoft.Office.Server.Search.Portability.SearchConfigurationWarnings SearchConfigurationWarnings { get; }

	bool ApplySpoRestrictions { get; }

	bool IsRemote { get; }
}
