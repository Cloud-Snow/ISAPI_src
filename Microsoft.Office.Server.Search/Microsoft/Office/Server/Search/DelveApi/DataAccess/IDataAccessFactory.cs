using System.Collections.Generic;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Signals;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess;

internal interface IDataAccessFactory
{
	Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery CreatePersonQuery(string queryText = null, int rowLimit = 100, int startRow = 0, string[] selectProperties = null, int lcid = 0);

	Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery CreateContentQuery(string queryText = null, int rowLimit = 100, int startRow = 0, bool addFilters = true, int cultureId = 0, bool isFillinQuery = false, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null);

	Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.ISharePointSearchQueryExecutor CreateQueryExecutor(Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient);

	Microsoft.Office.Server.Search.DelveApi.DataAccess.Signals.ISignalStore CreateSignalStore(Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient);

	Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz.IDocVizDataSource CreateDocViz();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.ILocalizationProvider CreateLocalizationProvider();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IAadGraphQueryExecutor CreateAadGraphQueryExecutor();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IServiceFabricUtilities CreateServiceFabricUtilities();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IOfficeGraphTenantUserStatusInfo CreateOfficeGraphTenantUserStatusInfo();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication CreateUserProfileApplication();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient CreateSharePointHttpClient();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient CreateYammerHttpClient();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer.IYammerExecutor CreateYammerExecutor(Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient);

	Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange.IExchangeDataProvider CreateExchangeDataProvider();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext CreateDelveApiContext();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange.OfficeGraphDataProvider CreateOfficeGraphDataProvider();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IPraiseDataSource CreatePraiseDataSource();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IActivityTagSuggestionsDataSource CreateActivityTagSuggestionsDataSource();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IDocumentPreviewDataSource CreateDocumentPreviewDataSource();

	Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AzureAdGraphProvider CreateAzureAdGraphProvider();
}
