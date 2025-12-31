using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.Events;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Monitoring;

internal class DiagnosticsCounterTraceAggregator : Microsoft.Office.Server.Search.Monitoring.QueryTraceAggregatorBase<MicrosoftSharePointProductsSharePointServerSearchTraceEventParser, Microsoft.Office.Server.Search.Monitoring.DiagnosticsCounterDataBuffer, Microsoft.Office.Server.Search.Monitoring.AggregatedDiagnosticsCounterDataBuffer, DataBuffer>
{
	private string tableName = "Search_DiagnosticsCounters";

	private string[] queryTableNames;

	private List<SPColumnDefinition> columnCache = new List<SPColumnDefinition>();

	private IList<SPColumnDefinition> Columns
	{
		get
		{
			if (columnCache.Count == 0)
			{
				columnCache.Add(new SPColumnDefinition("ApplicationId", SqlDbType.UniqueIdentifier));
				columnCache.Add(new SPColumnDefinition("TenantId", SqlDbType.NVarChar, 1024));
				columnCache.Add(new SPColumnDefinition("CounterKey", SqlDbType.NVarChar, 1024));
				columnCache.Add(new SPColumnDefinition("TotalValue", SqlDbType.BigInt));
				columnCache.Add(new SPColumnDefinition("NumEntries", SqlDbType.Int));
			}
			return columnCache;
		}
	}

	protected override string QueryHealthMonitoringComponent => "Counters";

	protected override string[] QueryTableNames
	{
		get
		{
			if (queryTableNames == null)
			{
				queryTableNames = new string[1] { tableName };
			}
			return queryTableNames;
		}
	}

	public override void ProvisionSchema(ILoggingProvider persist)
	{
		persist.CreateTable(tableName, Columns);
	}

	public override void Flush(ILoggingProvider persist)
	{
		Microsoft.Office.Server.Search.Monitoring.DiagnosticsCounterDataBuffer diagnosticsCounterDataBuffer = null;
		try
		{
			while ((diagnosticsCounterDataBuffer = PopNextReadyBuffer()) != null)
			{
				DateTime eventTime = diagnosticsCounterDataBuffer.EventTime;
				eventTime = new DateTime(eventTime.Year, eventTime.Month, eventTime.Day, eventTime.Hour, eventTime.Minute, 0, DateTimeKind.Utc);
				foreach (Microsoft.Office.Server.Search.Monitoring.AggregatedDiagnosticsCounterDataBuffer value in diagnosticsCounterDataBuffer.AggregatedQueryTimings.Values)
				{
					persist.WriteDataRowToServer(tableName, Columns, eventTime, Environment.MachineName, value.ApplicationId, ((object)value.TenantId) ?? ((object)DBNull.Value), ((object)value.CounterKey) ?? ((object)DBNull.Value), value.TotalValue, value.NumEntries);
				}
				diagnosticsCounterDataBuffer.AggregatedQueryTimings.Clear();
				diagnosticsCounterDataBuffer.VerboseQueryTimings.Clear();
			}
		}
		catch (Exception ex)
		{
			if (diagnosticsCounterDataBuffer != null)
			{
				PushBackReadyBuffer(diagnosticsCounterDataBuffer);
			}
			ULS.SendTraceTag(1978445u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Failed to flush diagnostics counter data. {0}", new object[1] { ex.ToString() }));
			throw;
		}
	}

	protected override void AttachParserEventHandlers(MicrosoftSharePointProductsSharePointServerSearchTraceEventParser parser)
	{
		parser.DiagnosticsCounter += onCounterReceived;
	}

	private void onCounterReceived(DiagnosticsCounterTraceEvent e)
	{
		AccessActiveBuffers(delegate(Dictionary<Guid, Microsoft.Office.Server.Search.Monitoring.DiagnosticsCounterDataBuffer> activeBuffers)
		{
			Guid guid = new Guid(e.ApplicationId);
			if (TraceDiagnosticsProvider.AreDiagnosticCountersEnabled(guid))
			{
				if (!activeBuffers.TryGetValue(guid, out var value))
				{
					value = new Microsoft.Office.Server.Search.Monitoring.DiagnosticsCounterDataBuffer
					{
						ApplicationId = guid
					};
					activeBuffers[guid] = value;
				}
				Microsoft.Office.Server.Search.Monitoring.AggregatedDiagnosticsCounterDataBuffer value2 = null;
				new Microsoft.Office.Server.Search.Monitoring.QueryHealthMonitoringSettingsWrapper(TraceDiagnosticsProvider.GetAggregatorSettings(guid, QueryHealthMonitoringComponent));
				string key = $"{e.ApplicationId}{e.TenantId ?? string.Empty}{e.CounterKey ?? string.Empty}";
				if (!value.AggregatedQueryTimings.TryGetValue(key, out value2))
				{
					value2 = new Microsoft.Office.Server.Search.Monitoring.AggregatedDiagnosticsCounterDataBuffer
					{
						ApplicationId = guid,
						TenantId = e.TenantId,
						CounterKey = e.CounterKey
					};
					value.AggregatedQueryTimings[key] = value2;
				}
				value2.TotalValue += e.Value;
				value2.NumEntries++;
			}
		});
	}
}
