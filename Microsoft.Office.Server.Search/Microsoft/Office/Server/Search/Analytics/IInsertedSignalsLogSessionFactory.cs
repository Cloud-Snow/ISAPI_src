using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Analytics;

internal interface IInsertedSignalsLogSessionFactory
{
	Microsoft.Office.Server.Search.Analytics.InsertedSignalsLogSession CreateLogSession(IEnumerable<AnalyticsSignal> signal);
}
