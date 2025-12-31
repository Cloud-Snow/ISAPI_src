using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Analytics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.lib.OM.Analytics;

public sealed class ContentSignalStoreClient : IContentSignalStoreClient
{
	private readonly IAnalyticsServiceApplication _ssaProxy;

	private readonly Microsoft.Office.Server.Search.Analytics.IInsertedSignalsLogSessionFactory _factory;

	internal static readonly Microsoft.Office.Server.Search.Analytics.InsertionPoint SharePointSignalInsertionPoint = Microsoft.Office.Server.Search.Analytics.InsertionPoint.InternalFrontEnd;

	public ContentSignalStoreClient()
		: this(GetSsaProxy(), new Microsoft.Office.Server.Search.Analytics.InsertedSignalsLogSessionFactory(SharePointSignalInsertionPoint, new Microsoft.Office.Server.Search.Analytics.InsertedSignalsSlapiLogger()))
	{
	}

	public ContentSignalStoreClient(IAnalyticsServiceApplication ssaProxy)
		: this(ssaProxy, new Microsoft.Office.Server.Search.Analytics.InsertedSignalsLogSessionFactory(SharePointSignalInsertionPoint, new Microsoft.Office.Server.Search.Analytics.InsertedSignalsSlapiLogger()))
	{
	}

	internal ContentSignalStoreClient(IAnalyticsServiceApplication ssaProxy, Microsoft.Office.Server.Search.Analytics.IInsertedSignalsLogSessionFactory factory)
	{
		if (ssaProxy == null)
		{
			ULS.SendTraceTag(6570267u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "IAnalyticsServiceApplication is null");
			throw new NullReferenceException("SearchServiceApplications proxy is null");
		}
		_ssaProxy = ssaProxy;
		_factory = factory;
	}

	private static IAnalyticsServiceApplication GetSsaProxy()
	{
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			ULS.SendTraceTag(6570268u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "SPFarm.Local is null");
			throw new NullReferenceException("SPFarm.Local");
		}
		SearchQueryAndSiteSettingsServiceProxy value = local.Services.GetValue<SearchQueryAndSiteSettingsServiceProxy>();
		if (value == null)
		{
			ULS.SendTraceTag(6570269u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "WebServiceProxy is null");
			throw new NullReferenceException("WebServiceProxy");
		}
		IAnalyticsServiceApplication analyticsServiceApplication = (IAnalyticsServiceApplication)value.ApplicationProxies.FirstOrDefault((SPServiceApplicationProxy proxy) => proxy is SearchServiceApplicationProxy);
		if (analyticsServiceApplication == null)
		{
			ULS.SendTraceTag(6570270u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "Could not find any SearchServiceApplicationProxy");
			throw new InvalidOperationException("SearchServiceApplicationProxy not found");
		}
		return analyticsServiceApplication;
	}

	public void SendAnalyticsSignals(IList<AnalyticsSignal> signals)
	{
		Microsoft.Office.Server.Search.Analytics.InsertedSignalsLogSession insertedSignalsLogSession = _factory.CreateLogSession(signals);
		try
		{
			_ssaProxy.SendAnalyticsSignals(signals);
		}
		catch (Exception exception)
		{
			insertedSignalsLogSession.ReadException(exception);
			throw;
		}
		finally
		{
			insertedSignalsLogSession.Log();
		}
	}
}
