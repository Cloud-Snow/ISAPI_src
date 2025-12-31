using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.SFEvents;
using System.Globalization;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Monitoring;

internal sealed class WordBreakerMonitoringEventAggregator : Microsoft.Office.Server.Search.Monitoring.TraceAggregator<MicrosoftOfficeServerSearchTraceEventParser, WordBreakerMonitoringDataBuffer>
{
	private const int MaxBufferSize = 2000;

	internal const string ApplicationIdColumnName = "ApplicationId";

	internal const string NodeNameColumnName = "NodeName";

	internal const string LanguageColumnName = "Language";

	internal const string InstancesColumnName = "InstanceCount";

	internal const string FailedtoLoadInstancesColumnName = "FailedInstanceCount";

	internal const string LoadedColumnName = "SuccessfullyLoaded";

	internal const string WordBreakerServiceIdColumnName = "WordBreakerServiceId";

	internal const string PartiallyProcessedTimeOutColumnName = "DocsTimedOut";

	internal const string PartiallyProcessedThresholdColumnName = "DocsExceededThreshold";

	internal const string DocumentsProcessedColumnName = "DocsProcessed";

	internal const string TokenizeRunsColumnName = "TokenizeRuns";

	internal const string InputCharactersColumnName = "InputCharacters";

	internal const string ProcessedCharactersColumnName = "ProcessedCharacters";

	internal const string TokensProducedColumnName = "TokensProduced";

	internal const string AltTokensProducedColumnName = "AltTokensProduced";

	internal const string AveDurationColumnName = "AveDuration";

	private Dictionary<string, WordBreakerMonitoringDataBuffer> aggregationBuffers = new Dictionary<string, WordBreakerMonitoringDataBuffer>();

	private TimeSpan flushInterval = new TimeSpan(0, 15, 0);

	private DateTime lastFlush = DateTime.UtcNow;

	private object bufferLock = new object();

	private static string wordBreakerMonitoringDataTableName = "Search_WordBreakerHealthMonitoringData";

	private List<SPColumnDefinition> wordBreakerMonitoringDataColumnCache = new List<SPColumnDefinition>();

	internal static string WordBreakerMonitoringDataTableName => wordBreakerMonitoringDataTableName;

	private IList<SPColumnDefinition> WordBreakerMonitoringDataColumns
	{
		get
		{
			if (wordBreakerMonitoringDataColumnCache.Count == 0)
			{
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("ApplicationId", SqlDbType.UniqueIdentifier));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("NodeName", SqlDbType.NVarChar, 128));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("WordBreakerServiceId", SqlDbType.UniqueIdentifier));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("Language", SqlDbType.NVarChar, 8));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("InstanceCount", SqlDbType.Int));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("FailedInstanceCount", SqlDbType.Int));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("SuccessfullyLoaded", SqlDbType.Bit));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("DocsTimedOut", SqlDbType.BigInt));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("DocsExceededThreshold", SqlDbType.BigInt));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("DocsProcessed", SqlDbType.BigInt));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("TokenizeRuns", SqlDbType.BigInt));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("InputCharacters", SqlDbType.BigInt));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("ProcessedCharacters", SqlDbType.BigInt));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("TokensProduced", SqlDbType.BigInt));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("AltTokensProduced", SqlDbType.BigInt));
				wordBreakerMonitoringDataColumnCache.Add(new SPColumnDefinition("AveDuration", SqlDbType.BigInt));
			}
			return wordBreakerMonitoringDataColumnCache;
		}
	}

	public override void ProvisionSchema(ILoggingProvider persist)
	{
		persist.CreateTable(wordBreakerMonitoringDataTableName, WordBreakerMonitoringDataColumns);
		ULS.SendTraceTag(2101764u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "LHS- Provisioned the UsageDB table: {0}", new object[1] { wordBreakerMonitoringDataTableName }));
	}

	public override void Flush(ILoggingProvider persist)
	{
		if (DateTime.UtcNow.Subtract(lastFlush) < flushInterval && aggregationBuffers.Count < 2000)
		{
			return;
		}
		ULS.SendTraceTag(2101765u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, string.Format(CultureInfo.InvariantCulture, "LHS- Entering Flush() in WordBreakerMonitoringEventAggregator, buffer count:{0}", new object[1] { aggregationBuffers.Count }));
		foreach (KeyValuePair<string, WordBreakerMonitoringDataBuffer> aggregationBuffer in aggregationBuffers)
		{
			persist.WriteDataRowToServer(wordBreakerMonitoringDataTableName, WordBreakerMonitoringDataColumns, aggregationBuffer.Value.EventTime.ToUniversalTime(), Environment.MachineName, aggregationBuffer.Value.ApplicationId, aggregationBuffer.Value.NodeName, aggregationBuffer.Value.ServiceId, aggregationBuffer.Value.Language, aggregationBuffer.Value.InstanceCount, aggregationBuffer.Value.FailedInstanceCount, aggregationBuffer.Value.SuccessfullyLoaded, aggregationBuffer.Value.PartiallyProcessedTimeOut, aggregationBuffer.Value.PartiallyProcessedThreshold, aggregationBuffer.Value.DocumentsProcessed, aggregationBuffer.Value.TokenizeRuns, aggregationBuffer.Value.InputCharacters, aggregationBuffer.Value.ProcessedCharacters, aggregationBuffer.Value.TokensProduced, aggregationBuffer.Value.AltTokensProduced, aggregationBuffer.Value.AveDuration);
			ULS.SendTraceTag(2101766u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, string.Format(CultureInfo.InvariantCulture, "LHS- Flush() in WordBreakerMonitoringEventAggregator: Persisted aggregated buffer. Key: {0}, Node: {1}", new object[2]
			{
				aggregationBuffer.Key,
				aggregationBuffer.Value.NodeName
			}));
		}
		lastFlush = DateTime.UtcNow;
		lock (bufferLock)
		{
			aggregationBuffers.Clear();
		}
	}

	protected override void AttachParserEventHandlers(MicrosoftOfficeServerSearchTraceEventParser parser)
	{
		parser.LinguisticsWordBreakerServiceMonitoring += OnLinguisticsWordBreakerServiceMonitoring;
	}

	private void OnLinguisticsWordBreakerServiceMonitoring(LinguisticsWordBreakerServiceMonitoringTraceEvent e)
	{
		ULS.SendTraceTag(2101767u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "LHS - Entering ETW listener for the event: {0}", new object[1] { e.EventName }));
		string key = string.Concat(e.ServiceId, e.Language);
		if (!aggregationBuffers.TryGetValue(key, out var value))
		{
			value = new WordBreakerMonitoringDataBuffer();
			value.ApplicationId = GetSSAId();
			value.NodeName = e.NodeName;
			value.ServiceId = e.ServiceId;
			value.Language = e.Language;
			aggregationBuffers.Add(key, value);
			ULS.SendTraceTag(2101768u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, string.Format(CultureInfo.InvariantCulture, "LHS- OnLinguisticsWordBreakerServiceMonitoring: Created a buffer for event: {0}, WBServiceId: {1}, Language: {2}", new object[3] { e.EventName, value.ServiceId, value.Language }));
		}
		value.InstanceCount = e.InstanceCount;
		value.FailedInstanceCount = e.FailedInstanceCount;
		value.SuccessfullyLoaded = e.LoadedSuccessfully == 1;
		value.PartiallyProcessedTimeOut = e.DocsTimedOutCount;
		value.PartiallyProcessedThreshold = e.DocsTruncatedOutCount;
		value.DocumentsProcessed = e.DocsProcessedCount;
		value.TokenizeRuns = e.TokenizeRuns;
		value.InputCharacters = e.InputCharacters;
		value.ProcessedCharacters = e.ProcessedCharacters;
		value.TokensProduced = e.TokensProduced;
		value.AltTokensProduced = e.AltTokensProduced;
		value.AveDuration = e.AccumulatedTime;
	}

	private static Guid GetSSAId()
	{
		SearchServiceApplication searchServiceApplication = SearchService.Service.SearchApplications.First() as SearchServiceApplication;
		if (!(searchServiceApplication == null))
		{
			return searchServiceApplication.Id;
		}
		return Guid.Empty;
	}
}
