using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Analytics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.lib.OM.Analytics;

public sealed class SearchSignalStoreClient : ISearchSignalStoreClient
{
	private readonly Microsoft.Office.Server.Search.Analytics.IInsertedSignalsLogSessionFactory _factory;

	private readonly IAnalyticsServiceApplication _ssa;

	internal static readonly Microsoft.Office.Server.Search.Analytics.InsertionPoint SearchSignalInsertionPoint = Microsoft.Office.Server.Search.Analytics.InsertionPoint.InternalBackEnd;

	public SearchSignalStoreClient()
		: this(GetSsa(), new Microsoft.Office.Server.Search.Analytics.InsertedSignalsLogSessionFactory(SearchSignalInsertionPoint, new Microsoft.Office.Server.Search.Analytics.InsertedSignalsSlapiLogger()))
	{
	}

	public SearchSignalStoreClient(IAnalyticsServiceApplication ssa)
		: this(ssa, new Microsoft.Office.Server.Search.Analytics.InsertedSignalsLogSessionFactory(SearchSignalInsertionPoint, new Microsoft.Office.Server.Search.Analytics.InsertedSignalsSlapiLogger()))
	{
	}

	internal SearchSignalStoreClient(IAnalyticsServiceApplication ssa, Microsoft.Office.Server.Search.Analytics.IInsertedSignalsLogSessionFactory factory)
	{
		if (ssa == null)
		{
			ULS.SendTraceTag(6570271u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "SearchServiceApplication is null");
			throw new NullReferenceException("SearchServiceApplication is null");
		}
		_ssa = ssa;
		_factory = factory;
	}

	private static ISearchServiceApplication GetSsa()
	{
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			ULS.SendTraceTag(6570272u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "SPFarm.Local is null");
			throw new NullReferenceException("SPFarm.Local");
		}
		SearchService service = SearchService.GetService(local);
		if (service == null)
		{
			ULS.SendTraceTag(6570273u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "searchService is null");
			throw new NullReferenceException("searchService");
		}
		if (!service.SearchServiceApplications.Any())
		{
			ULS.SendTraceTag(6570274u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "No SearchServiceApplication available");
			throw new Exception("SearchService.SearchApplications");
		}
		return service.SearchServiceApplications.First();
	}

	public void SendAnalyticsSignals(IList<AnalyticsSignal> signals)
	{
		Microsoft.Office.Server.Search.Analytics.InsertedSignalsLogSession insertedSignalsLogSession = _factory.CreateLogSession(signals);
		try
		{
			_ssa.SendAnalyticsSignals(signals);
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
