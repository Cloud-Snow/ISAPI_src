using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

internal class InsertedSignalsSlapiLogger : Microsoft.Office.Server.Search.Analytics.IInsertedSignalsLogger
{
	public void Log(Microsoft.Office.Server.Search.Analytics.InsertedSignalsLoggerData data)
	{
		InsertedSignals usageEvent = new InsertedSignals(data.InsertionPointValue, data.NumberOfSignals, data.NumberOfCharactersInBatch, data.Exception, data.NumberOfWrittenSignals, data.InsertionTime, data.DurationInMilliseconds, data.IsClientError, data.SignalsSource, data.NumberOfDifferentUsers);
		SPSimpleUsageEventLog.WriteLog(usageEvent);
	}
}
