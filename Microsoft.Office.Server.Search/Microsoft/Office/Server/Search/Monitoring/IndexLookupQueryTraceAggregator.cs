using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.SFEvents;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Monitoring;

internal class IndexLookupQueryTraceAggregator : Microsoft.Office.Server.Search.Monitoring.QueryTraceAggregatorBase<MicrosoftOfficeServerSearchTraceEventParser, Microsoft.Office.Server.Search.Monitoring.IndexLookupQueryLatencyDataBuffer, Microsoft.Office.Server.Search.Monitoring.AggregatedIndexLookupQueryLatencyDataBuffer, Microsoft.Office.Server.Search.Monitoring.VerboseIndexLookupQueryLatencyDataBuffer>
{
	private const string PerMinuteLatencyTableName = "Search_PerMinuteIndexLookupQueryLatency";

	private const string VerboseLatencyTableName = "Search_VerboseIndexLookupQueryLatency";

	private string[] queryTableNames;

	private Microsoft.Office.Server.Search.Monitoring.QueryTagTraceAggregator m_queryTagAggregator;

	private readonly List<SPColumnDefinition> perMinuteLatencyColumnCache = new List<SPColumnDefinition>();

	private readonly List<SPColumnDefinition> verboseLatencyColumnCache = new List<SPColumnDefinition>();

	private IList<SPColumnDefinition> PerMinuteLatencyColumns
	{
		get
		{
			if (perMinuteLatencyColumnCache.Count == 0)
			{
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("ApplicationId", SqlDbType.UniqueIdentifier));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("TenantId", SqlDbType.NVarChar, 1024));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("ApplicationType", SqlDbType.NVarChar, 1024));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("ResultPageUrl", SqlDbType.NVarChar, 4000));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("ImsFlow", SqlDbType.NVarChar, 1024));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("CustomTags", SqlDbType.NVarChar, 4000));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("NumQueries", SqlDbType.Int));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("TotalQueryTimeMs", SqlDbType.Int));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("FirstPassMs", SqlDbType.Int));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("SecondPassMs", SqlDbType.Int));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("TangoTimeMs", SqlDbType.Int));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("MergeTimeMs", SqlDbType.Int));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("QueryLookupMs", SqlDbType.Int));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("DocSumLookupMs", SqlDbType.Int));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("AverageQueuingTimeMs", SqlDbType.Int));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("AverageTransferTimeMs", SqlDbType.Int));
			}
			return perMinuteLatencyColumnCache;
		}
	}

	private IList<SPColumnDefinition> VerboseLatencyColumns
	{
		get
		{
			if (verboseLatencyColumnCache.Count == 0)
			{
				verboseLatencyColumnCache.Add(new SPColumnDefinition("ApplicationId", SqlDbType.UniqueIdentifier));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("NodeName", SqlDbType.NVarChar, 256));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("CorrelationId", SqlDbType.UniqueIdentifier));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("TotalQueryTimeMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("QueryTree", SqlDbType.NVarChar, 4000));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("OperationType", SqlDbType.Bit));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("FirstPassMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("SecondPassMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("TangoTimeMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("MergeTimeMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("QueryLookupMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("DocSumLookupMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("AverageQueuingTimeMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("AverageTransferTimeMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("TotalHits", SqlDbType.BigInt));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("TotalHitsWithDuplicates", SqlDbType.BigInt));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("TotalBytesReceived", SqlDbType.BigInt));
			}
			return verboseLatencyColumnCache;
		}
	}

	protected override string QueryHealthMonitoringComponent => "IndexEngine";

	protected override string[] QueryTableNames
	{
		get
		{
			if (queryTableNames == null)
			{
				queryTableNames = new string[2] { "Search_PerMinuteIndexLookupQueryLatency", "Search_VerboseIndexLookupQueryLatency" };
			}
			return queryTableNames;
		}
	}

	public IndexLookupQueryTraceAggregator(Microsoft.Office.Server.Search.Monitoring.QueryTagTraceAggregator queryTagAggregator)
	{
		m_queryTagAggregator = queryTagAggregator;
	}

	public override void ProvisionSchema(ILoggingProvider persist)
	{
		persist.CreateTable("Search_PerMinuteIndexLookupQueryLatency", PerMinuteLatencyColumns);
		persist.CreateTable("Search_VerboseIndexLookupQueryLatency", VerboseLatencyColumns);
	}

	public override void Flush(ILoggingProvider persist)
	{
		Microsoft.Office.Server.Search.Monitoring.IndexLookupQueryLatencyDataBuffer indexLookupQueryLatencyDataBuffer = null;
		try
		{
			while ((indexLookupQueryLatencyDataBuffer = PopNextReadyBuffer()) != null)
			{
				DateTime eventTime = indexLookupQueryLatencyDataBuffer.EventTime;
				eventTime = new DateTime(eventTime.Year, eventTime.Month, eventTime.Day, eventTime.Hour, eventTime.Minute, 0, DateTimeKind.Utc);
				foreach (Microsoft.Office.Server.Search.Monitoring.AggregatedIndexLookupQueryLatencyDataBuffer value in indexLookupQueryLatencyDataBuffer.AggregatedQueryTimings.Values)
				{
					persist.WriteDataRowToServer("Search_PerMinuteIndexLookupQueryLatency", PerMinuteLatencyColumns, eventTime, Environment.MachineName, indexLookupQueryLatencyDataBuffer.ApplicationId, ((object)value.TenantId) ?? ((object)DBNull.Value), ((object)value.ApplicationType) ?? ((object)DBNull.Value), ((object)value.ResultPageUrl) ?? ((object)DBNull.Value), ((object)value.ImsFlow) ?? ((object)DBNull.Value), ((object)value.CustomTags) ?? ((object)DBNull.Value), value.NumQueries, value.TotalQueryTimeMs, value.FirstPassMs, value.SecondPassMs, value.TangoTimeMs, value.MergeTimeMs, value.QueryLookupMs, value.DocSumLookupMs, value.AverageQueuingTimeMs, value.AverageTransferTimeMs);
				}
				foreach (Microsoft.Office.Server.Search.Monitoring.VerboseIndexLookupQueryLatencyDataBuffer value2 in indexLookupQueryLatencyDataBuffer.VerboseQueryTimings.Values)
				{
					eventTime = value2.EventTime;
					eventTime = new DateTime(eventTime.Year, eventTime.Month, eventTime.Day, eventTime.Hour, eventTime.Minute, 0, DateTimeKind.Utc);
					persist.WriteDataRowToServer("Search_VerboseIndexLookupQueryLatency", VerboseLatencyColumns, eventTime, Environment.MachineName, indexLookupQueryLatencyDataBuffer.ApplicationId, value2.NodeName, value2.CorrelationId, value2.TotalQueryTimeMs, value2.QueryTree, value2.OperationType, value2.FirstPassMs, value2.SecondPassMs, value2.TangoTimeMs, value2.MergeTimeMs, value2.QueryLookupMs, value2.DocSumLookupMs, value2.AverageQueuingTimeMs, value2.AverageTransferTimeMs, value2.TotalHits, value2.TotalHitsWithDuplicates, value2.TotalBytesReceived);
				}
				indexLookupQueryLatencyDataBuffer.AggregatedQueryTimings.Clear();
				indexLookupQueryLatencyDataBuffer.VerboseQueryTimings.Clear();
			}
		}
		catch (Exception ex)
		{
			if (indexLookupQueryLatencyDataBuffer != null)
			{
				PushBackReadyBuffer(indexLookupQueryLatencyDataBuffer);
			}
			ULS.SendTraceTag(602783u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Failed to flush query trace monitoring data for IndexLookupQueryTraceAggregator. {0}", new object[1] { ex }));
			throw;
		}
	}

	protected override void AttachParserEventHandlers(MicrosoftOfficeServerSearchTraceEventParser parser)
	{
		parser.Search_SPQueryLookup += OnIndexLookupDone;
	}

	private void OnIndexLookupDone(Search_SPQueryLookupTraceEvent e)
	{
		AccessActiveBuffers(delegate(Dictionary<Guid, Microsoft.Office.Server.Search.Monitoring.IndexLookupQueryLatencyDataBuffer> activeBuffers)
		{
			Guid applicationId = e.ApplicationId;
			Guid correlationId = e.CorrelationId;
			if (!activeBuffers.TryGetValue(applicationId, out var value))
			{
				Microsoft.Office.Server.Search.Monitoring.IndexLookupQueryLatencyDataBuffer indexLookupQueryLatencyDataBuffer = new Microsoft.Office.Server.Search.Monitoring.IndexLookupQueryLatencyDataBuffer
				{
					ApplicationId = applicationId
				};
				value = (activeBuffers[applicationId] = indexLookupQueryLatencyDataBuffer);
			}
			bool flag = string.Equals(e.OperationType, "Query", StringComparison.InvariantCultureIgnoreCase);
			Microsoft.Office.Server.Search.Monitoring.QueryHealthMonitoringSettingsWrapper queryHealthMonitoringSettingsWrapper = new Microsoft.Office.Server.Search.Monitoring.QueryHealthMonitoringSettingsWrapper(TraceDiagnosticsProvider.GetAggregatorSettings(applicationId, QueryHealthMonitoringComponent));
			Microsoft.Office.Server.Search.Monitoring.VerboseQueryTagDataBuffer verboseBuffer = m_queryTagAggregator.GetVerboseBuffer(applicationId, correlationId);
			if (flag)
			{
				Microsoft.Office.Server.Search.Monitoring.AggregatedIndexLookupQueryLatencyDataBuffer value2 = null;
				string key = applicationId.ToString();
				if (verboseBuffer != null && queryHealthMonitoringSettingsWrapper != null)
				{
					key = queryHealthMonitoringSettingsWrapper.GetAggregatedBufferKey(verboseBuffer);
				}
				if (!value.AggregatedQueryTimings.TryGetValue(key, out value2))
				{
					value2 = new Microsoft.Office.Server.Search.Monitoring.AggregatedIndexLookupQueryLatencyDataBuffer
					{
						ApplicationId = applicationId
					};
					if (verboseBuffer != null && queryHealthMonitoringSettingsWrapper != null)
					{
						value2.TenantId = queryHealthMonitoringSettingsWrapper.GetTenantId(verboseBuffer);
						value2.ApplicationType = queryHealthMonitoringSettingsWrapper.GetApplicationType(verboseBuffer);
						value2.ResultPageUrl = queryHealthMonitoringSettingsWrapper.GetResultPageUrl(verboseBuffer);
						value2.ImsFlow = queryHealthMonitoringSettingsWrapper.GetImsFlow(verboseBuffer);
						value2.CustomTags = queryHealthMonitoringSettingsWrapper.GetCustomTags(verboseBuffer);
					}
					value.AggregatedQueryTimings[key] = value2;
				}
				value2.NumQueries++;
				value2.TotalQueryTimeMs += Convert.ToInt32(e.TotalMarsLookupTime);
				value2.FirstPassMs += Convert.ToInt32(e.FirstPassTime);
				value2.SecondPassMs += Convert.ToInt32(e.SecondPassTime);
				value2.TangoTimeMs += Convert.ToInt32(e.TangoTime);
				value2.MergeTimeMs += Convert.ToInt32(e.MergeTime);
				value2.QueryLookupMs += Convert.ToInt32(e.QueryLookupTime);
				value2.DocSumLookupMs += Convert.ToInt32(e.DocSumLookupTime);
				value2.AverageQueuingTimeMs += Convert.ToInt32(e.AverageQueuingTime);
				value2.AverageTransferTimeMs += Convert.ToInt32(e.AverageTransferTime);
			}
			if (TraceDiagnosticsProvider.IsVerboseQueryMonitoringEnabled(applicationId) || queryHealthMonitoringSettingsWrapper.ShouldLogVerboseQuery(verboseBuffer, Convert.ToInt32(e.TotalMarsLookupTime)))
			{
				Microsoft.Office.Server.Search.Monitoring.VerboseIndexLookupQueryLatencyDataBuffer value3 = new Microsoft.Office.Server.Search.Monitoring.VerboseIndexLookupQueryLatencyDataBuffer
				{
					ApplicationId = applicationId,
					NodeName = e.NodeName,
					CorrelationId = correlationId,
					TotalQueryTimeMs = Convert.ToInt32(e.TotalMarsLookupTime),
					QueryTree = string.Empty,
					OperationType = flag,
					FirstPassMs = Convert.ToInt32(e.FirstPassTime),
					SecondPassMs = Convert.ToInt32(e.SecondPassTime),
					TangoTimeMs = Convert.ToInt32(e.TangoTime),
					MergeTimeMs = Convert.ToInt32(e.MergeTime),
					QueryLookupMs = Convert.ToInt32(e.QueryLookupTime),
					DocSumLookupMs = Convert.ToInt32(e.DocSumLookupTime),
					AverageQueuingTimeMs = Convert.ToInt32(e.AverageQueuingTime),
					AverageTransferTimeMs = Convert.ToInt32(e.AverageTransferTime),
					TotalHits = e.TotalHits,
					TotalHitsWithDuplicates = e.TotalHitsWithDuplicates,
					TotalBytesReceived = e.TotalBytesReceived
				};
				value.VerboseQueryTimings[correlationId.ToString()] = value3;
			}
		});
	}
}
