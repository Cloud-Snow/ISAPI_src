using System;
using System.Collections.Generic;
using System.Net;
using System.Web;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Signals;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess;

internal sealed class DataAccessFactory : Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory
{
	private readonly HttpContext httpContext;

	private readonly SPContext spContext;

	private bool? edogFwd;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz.IDocVizDataSource docVizDataSource;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IServiceFabricUtilities serviceFabricUtilities;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IOfficeGraphTenantUserStatusInfo officeGraphTenantUserStatusInfo;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication userProfileApplication;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext delveApiContext;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange.IExchangeDataProvider exchangeDataProvider;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IPraiseDataSource praiseDataSource;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IAadGraphQueryExecutor aadGraphQueryExecutor;

	private Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient sharePointHttpClient;

	private bool EdogFwd
	{
		get
		{
			if (!edogFwd.HasValue)
			{
				edogFwd = CreateDelveApiContext().EdogFwdOverride;
			}
			return edogFwd.Value;
		}
	}

	public DataAccessFactory(HttpContext httpContext, CookieCollection authOverrideCookies = null)
	{
		this.httpContext = httpContext;
		spContext = SPContext.Current;
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery CreatePersonQuery(string queryText = null, int rowLimit = 100, int startRow = 0, string[] selectProperties = null, int lcid = 0)
	{
		if (EdogFwd)
		{
			return Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreatePersonQuery<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery>(CreateDelveApiContext(), queryText, rowLimit, startRow, selectProperties, lcid);
		}
		return Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreatePersonQuery<Microsoft.Office.Server.Search.DelveApi.SharePointSearchQueryOm>(CreateDelveApiContext(), queryText, rowLimit, startRow, selectProperties, lcid);
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery CreateContentQuery(string queryText = null, int rowLimit = 100, int startRow = 0, bool addFilters = true, int cultureId = 0, bool isFillinQuery = false, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		if (EdogFwd)
		{
			return Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreateContentQuery<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery>(CreateDelveApiContext(), queryText, rowLimit, startRow, addFilters, cultureId, isFillinQuery, excludedItemTypes);
		}
		return Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreateContentQuery<Microsoft.Office.Server.Search.DelveApi.SharePointSearchQueryOm>(CreateDelveApiContext(), queryText, rowLimit, startRow, addFilters, cultureId, isFillinQuery, excludedItemTypes);
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.ISharePointSearchQueryExecutor CreateQueryExecutor(Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient)
	{
		if (!EdogFwd)
		{
			return new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchOm(CreateDelveApiContext());
		}
		return new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchRestApi(CreateDelveApiContext(), httpClient);
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.Signals.ISignalStore CreateSignalStore(Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient)
	{
		if (!EdogFwd)
		{
			return new Microsoft.Office.Server.Search.DelveApi.DataAccess.Signals.SignalStoreOm(CreateDelveApiContext());
		}
		return new Microsoft.Office.Server.Search.DelveApi.DataAccess.Signals.SignalStoreRestApi(CreateDelveApiContext(), httpClient);
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz.IDocVizDataSource CreateDocViz()
	{
		return docVizDataSource ?? (docVizDataSource = new Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz.SharePointDocVizDataSource(CreateDelveApiContext(), this));
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.ILocalizationProvider CreateLocalizationProvider()
	{
		throw new NotImplementedException();
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IAadGraphQueryExecutor CreateAadGraphQueryExecutor()
	{
		return aadGraphQueryExecutor ?? (aadGraphQueryExecutor = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.AadGraphQueryExecutor(new Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphHttpClient(CreateDelveApiContext()), CreateServiceFabricUtilities()));
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IServiceFabricUtilities CreateServiceFabricUtilities()
	{
		return serviceFabricUtilities ?? (serviceFabricUtilities = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.SharePointOmUtilities());
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IOfficeGraphTenantUserStatusInfo CreateOfficeGraphTenantUserStatusInfo()
	{
		return officeGraphTenantUserStatusInfo ?? (officeGraphTenantUserStatusInfo = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.OfficeGraphStatusSharePointOm());
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication CreateUserProfileApplication()
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication obj = this.userProfileApplication;
		if (obj == null)
		{
			object userProfileApplicationRestApi;
			if (!EdogFwd)
			{
				Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication userProfileApplication = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.UserProfileApplicationOM();
				userProfileApplicationRestApi = userProfileApplication;
			}
			else
			{
				userProfileApplicationRestApi = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.UserProfileApplicationRestApi(CreateDelveApiContext(), CreateSharePointHttpClient());
			}
			Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication userProfileApplication2 = (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication)userProfileApplicationRestApi;
			this.userProfileApplication = (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication)userProfileApplicationRestApi;
			obj = userProfileApplication2;
		}
		return obj;
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient CreateSharePointHttpClient()
	{
		return sharePointHttpClient ?? (sharePointHttpClient = new Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.SharePointHttpClient(CreateDelveApiContext()));
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient CreateYammerHttpClient()
	{
		return new Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.YammerSharePointHttpClient(CreateDelveApiContext());
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer.IYammerExecutor CreateYammerExecutor(Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient)
	{
		return new Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer.YammerRestApi(httpClient);
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext CreateDelveApiContext()
	{
		return delveApiContext ?? (delveApiContext = new Microsoft.Office.Server.Search.DelveApi.DataAccess.DelveApiContext(httpContext, spContext));
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange.IExchangeDataProvider CreateExchangeDataProvider()
	{
		return exchangeDataProvider ?? (exchangeDataProvider = new Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange.ExchangeDataProvider(CreateDelveApiContext()));
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IPraiseDataSource CreatePraiseDataSource()
	{
		return praiseDataSource ?? (praiseDataSource = new Microsoft.Office.Server.Search.DelveApi.PraiseDataSourceOm(spContext));
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IActivityTagSuggestionsDataSource CreateActivityTagSuggestionsDataSource()
	{
		if (!EdogFwd)
		{
			return new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.ActivityTagSuggestionsDataSourceOm(CreateDelveApiContext());
		}
		return new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.ActivityTagSuggestionsDataSourceRest(CreateDelveApiContext(), CreateSharePointHttpClient());
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange.OfficeGraphDataProvider CreateOfficeGraphDataProvider()
	{
		return new Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange.OfficeGraphDataProvider(CreateDelveApiContext());
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IDocumentPreviewDataSource CreateDocumentPreviewDataSource()
	{
		return new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.DocumentPreviewDataSourceRestApi(CreateDelveApiContext(), CreateSharePointHttpClient());
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AzureAdGraphProvider CreateAzureAdGraphProvider()
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphHttpClient aadGraphHttpClient = new Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphHttpClient(CreateDelveApiContext(), TracingHttpMessageHandlerFactory.GetHttpMessageHandler(new LoggingHttpClientHandler(), "AAD"));
		return new Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AzureAdGraphProvider(CreateDelveApiContext(), aadGraphHttpClient);
	}
}
