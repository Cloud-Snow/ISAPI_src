using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Analytics;

internal class InsertedSignalsLogSessionFactory : Microsoft.Office.Server.Search.Analytics.IInsertedSignalsLogSessionFactory
{
	private readonly Microsoft.Office.Server.Search.Analytics.InsertionPoint _insertionPoint;

	private readonly Microsoft.Office.Server.Search.Analytics.IInsertedSignalsLogger _logger;

	public InsertedSignalsLogSessionFactory(Microsoft.Office.Server.Search.Analytics.InsertionPoint insertionPoint, Microsoft.Office.Server.Search.Analytics.IInsertedSignalsLogger logger)
	{
		_insertionPoint = insertionPoint;
		_logger = logger;
	}

	public Microsoft.Office.Server.Search.Analytics.InsertedSignalsLogSession CreateLogSession(IEnumerable<AnalyticsSignal> signals)
	{
		return new Microsoft.Office.Server.Search.Analytics.InsertedSignalsLogSession(_insertionPoint, signals, _logger);
	}
}
