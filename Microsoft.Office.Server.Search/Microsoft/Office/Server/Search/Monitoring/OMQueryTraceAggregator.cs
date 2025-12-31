using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.Events;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Monitoring;

internal class OMQueryTraceAggregator : Microsoft.Office.Server.Search.Monitoring.QueryTraceAggregatorBase<MicrosoftSharePointProductsSharePointServerSearchTraceEventParser, OMQueryLatencyDataBuffer, AggregatedOMQueryLatencyDataBuffer, VerboseOMQueryLatencyDataBuffer>
{
	private string perMinuteLatencyTableName = "Search_PerMinuteTotalOMQueryLatency";

	private string verboseLatencyTableName = "Search_VerboseOMQueryLatency";

	private string bucketedLatencyTableName = "Search_BucketedOMQueryLatency";

	private string[] queryTableNames;

	private List<SPColumnDefinition> perMinuteLatencyColumnCache = new List<SPColumnDefinition>();

	private List<SPColumnDefinition> verboseLatencyColumnCache = new List<SPColumnDefinition>();

	private List<SPColumnDefinition> bucketLatencyColumnCache = new List<SPColumnDefinition>();

	private IList<SPColumnDefinition> perMinuteLatencyColumns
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
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("IMSProxyTimeMs", SqlDbType.Int));
				perMinuteLatencyColumnCache.Add(new SPColumnDefinition("QPTimeMs", SqlDbType.Int));
			}
			return perMinuteLatencyColumnCache;
		}
	}

	private IList<SPColumnDefinition> verboseLatencyColumns
	{
		get
		{
			if (verboseLatencyColumnCache.Count == 0)
			{
				verboseLatencyColumnCache.Add(new SPColumnDefinition("ApplicationId", SqlDbType.UniqueIdentifier));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("CorrelationId", SqlDbType.UniqueIdentifier));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("TotalQueryTimeMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("IMSProxyTimeMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("QPTimeMs", SqlDbType.Int));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("QueryTerms", SqlDbType.NVarChar, 4000));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("QPMachine", SqlDbType.NVarChar, 500));
				verboseLatencyColumnCache.Add(new SPColumnDefinition("NumHitsRequested", SqlDbType.Int));
			}
			return verboseLatencyColumnCache;
		}
	}

	private IList<SPColumnDefinition> bucketLatencyColumns
	{
		get
		{
			if (bucketLatencyColumnCache.Count == 0)
			{
				bucketLatencyColumnCache.Add(new SPColumnDefinition("ApplicationId", SqlDbType.UniqueIdentifier));
				bucketLatencyColumnCache.Add(new SPColumnDefinition("TenantId", SqlDbType.NVarChar, 1024));
				bucketLatencyColumnCache.Add(new SPColumnDefinition("ApplicationType", SqlDbType.NVarChar, 1024));
				bucketLatencyColumnCache.Add(new SPColumnDefinition("ResultPageUrl", SqlDbType.NVarChar, 4000));
				bucketLatencyColumnCache.Add(new SPColumnDefinition("ImsFlow", SqlDbType.NVarChar, 1024));
				bucketLatencyColumnCache.Add(new SPColumnDefinition("CustomTags", SqlDbType.NVarChar, 4000));
				bucketLatencyColumnCache.Add(new SPColumnDefinition("NumQueries", SqlDbType.Int));
				bucketLatencyColumnCache.Add(new SPColumnDefinition("TotalQueryTimeMs", SqlDbType.Int));
			}
			return bucketLatencyColumnCache;
		}
	}

	protected override string QueryHealthMonitoringComponent => "Overall";

	protected override string[] QueryTableNames
	{
		get
		{
			if (queryTableNames == null)
			{
				queryTableNames = new string[3] { perMinuteLatencyTableName, verboseLatencyTableName, bucketedLatencyTableName };
			}
			return queryTableNames;
		}
	}

	public override void ProvisionSchema(ILoggingProvider persist)
	{
		persist.CreateTable(perMinuteLatencyTableName, perMinuteLatencyColumns);
		persist.CreateTable(verboseLatencyTableName, verboseLatencyColumns);
		persist.CreateTable(bucketedLatencyTableName, bucketLatencyColumns);
	}

	public override void Flush(ILoggingProvider persist)
	{
		OMQueryLatencyDataBuffer oMQueryLatencyDataBuffer = null;
		try
		{
			while ((oMQueryLatencyDataBuffer = PopNextReadyBuffer()) != null)
			{
				foreach (AggregatedOMQueryLatencyDataBuffer value in oMQueryLatencyDataBuffer.AggregatedQueryTimings.Values)
				{
					DateTime eventTime = value.EventTime;
					eventTime = new DateTime(eventTime.Year, eventTime.Month, eventTime.Day, eventTime.Hour, eventTime.Minute, 0, DateTimeKind.Utc);
					persist.WriteDataRowToServer(perMinuteLatencyTableName, perMinuteLatencyColumns, eventTime, value.MachineName, oMQueryLatencyDataBuffer.ApplicationId, string.IsNullOrEmpty(value.TenantId) ? ((IConvertible)DBNull.Value) : ((IConvertible)value.TenantId), string.IsNullOrEmpty(value.ApplicationType) ? ((IConvertible)DBNull.Value) : ((IConvertible)value.ApplicationType), string.IsNullOrEmpty(value.ResultPageUrl) ? ((IConvertible)DBNull.Value) : ((IConvertible)value.ResultPageUrl), string.IsNullOrEmpty(value.ImsFlow) ? ((IConvertible)DBNull.Value) : ((IConvertible)value.ImsFlow), string.IsNullOrEmpty(value.CustomTags) ? ((IConvertible)DBNull.Value) : ((IConvertible)value.CustomTags), value.NumQueries, value.TotalQueryTimeMs, value.IMSProxyTimeMs, value.QPTimeMs);
				}
				oMQueryLatencyDataBuffer.AggregatedQueryTimings.Clear();
				foreach (VerboseOMQueryLatencyDataBuffer value2 in oMQueryLatencyDataBuffer.VerboseQueryTimings.Values)
				{
					DateTime eventTime = value2.EventTime;
					eventTime = new DateTime(eventTime.Year, eventTime.Month, eventTime.Day, eventTime.Hour, eventTime.Minute, 0, DateTimeKind.Utc);
					persist.WriteDataRowToServer(verboseLatencyTableName, verboseLatencyColumns, eventTime, value2.MachineName, oMQueryLatencyDataBuffer.ApplicationId, value2.CorrelationId, value2.TotalQueryTimeMs, value2.IMSProxyTimeMs, value2.QPTimeMs, (!string.IsNullOrEmpty(value2.QueryTerms) && value2.QueryTerms.Length > 4000) ? value2.QueryTerms.Substring(0, 4000) : value2.QueryTerms, value2.QPMachine, value2.NumHitsRequested);
				}
				oMQueryLatencyDataBuffer.VerboseQueryTimings.Clear();
				foreach (Dictionary<int, AggregatedOMQueryLatencyDataBuffer> value3 in oMQueryLatencyDataBuffer.bucketedQueryTimings.Values)
				{
					foreach (AggregatedOMQueryLatencyDataBuffer value4 in value3.Values)
					{
						DateTime eventTime = value4.EventTime;
						eventTime = new DateTime(eventTime.Year, eventTime.Month, eventTime.Day, eventTime.Hour, eventTime.Minute, 0, DateTimeKind.Utc);
						persist.WriteDataRowToServer(bucketedLatencyTableName, bucketLatencyColumns, eventTime, value4.MachineName, oMQueryLatencyDataBuffer.ApplicationId, string.IsNullOrEmpty(value4.TenantId) ? ((IConvertible)DBNull.Value) : ((IConvertible)value4.TenantId), string.IsNullOrEmpty(value4.ApplicationType) ? ((IConvertible)DBNull.Value) : ((IConvertible)value4.ApplicationType), string.IsNullOrEmpty(value4.ResultPageUrl) ? ((IConvertible)DBNull.Value) : ((IConvertible)value4.ResultPageUrl), string.IsNullOrEmpty(value4.ImsFlow) ? ((IConvertible)DBNull.Value) : ((IConvertible)value4.ImsFlow), string.IsNullOrEmpty(value4.CustomTags) ? ((IConvertible)DBNull.Value) : ((IConvertible)value4.CustomTags), value4.NumQueries, value4.TotalQueryTimeMs);
					}
				}
				oMQueryLatencyDataBuffer.bucketedQueryTimings.Clear();
			}
		}
		catch (Exception ex)
		{
			if (oMQueryLatencyDataBuffer != null)
			{
				PushBackReadyBuffer(oMQueryLatencyDataBuffer);
			}
			ULS.SendTraceTag(1684830002u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Failed to flush query trace monitoring data. {0}", new object[1] { ex.ToString() }));
			throw;
		}
	}

	protected override void AttachParserEventHandlers(MicrosoftSharePointProductsSharePointServerSearchTraceEventParser parser)
	{
		parser.OMQueryTimingsReceived += onOMQueryTimingsReceived;
		parser.OMQueryVerboseTimingsReceived += onOMQueryVerboseTimingsReceived;
		parser.OMQueryBucketTimingsReceived += onOMQueryBucketTimingsReceived;
	}

	private void onOMQueryTimingsReceived(OMQueryTimingsReceivedTraceEvent e)
	{
		AccessActiveBuffers(delegate(Dictionary<Guid, OMQueryLatencyDataBuffer> activeBuffers)
		{
			Guid guid = new Guid(e.ApplicationId);
			if (!activeBuffers.TryGetValue(guid, out var value))
			{
				value = new OMQueryLatencyDataBuffer
				{
					ApplicationId = guid
				};
				activeBuffers[guid] = value;
			}
			AggregatedOMQueryLatencyDataBuffer value2 = new AggregatedOMQueryLatencyDataBuffer
			{
				EventTime = e.LogTime.ToUniversalTime(),
				MachineName = e.MachineName,
				NumQueries = e.NumQueries,
				TotalQueryTimeMs = e.TotalQueryTimeMs,
				IMSProxyTimeMs = e.IMSProxyTimeMs,
				QPTimeMs = e.QPTimeMs,
				ApplicationType = e.ApplicationType,
				ResultPageUrl = e.ResultPageUrl,
				ImsFlow = e.ImsFlow,
				TenantId = e.TenantId,
				CustomTags = e.CustomTags
			};
			int num = value.AggregatedQueryTimings.Count + 1;
			value.AggregatedQueryTimings.Add(num.ToString(), value2);
		});
	}

	private void onOMQueryVerboseTimingsReceived(OMQueryVerboseTimingsReceivedTraceEvent e)
	{
		AccessActiveBuffers(delegate(Dictionary<Guid, OMQueryLatencyDataBuffer> activeBuffers)
		{
			Guid guid = new Guid(e.ApplicationId);
			Guid correlationId = new Guid(e.CorrelationId);
			if (!activeBuffers.TryGetValue(guid, out var value))
			{
				value = new OMQueryLatencyDataBuffer
				{
					ApplicationId = guid
				};
				activeBuffers[guid] = value;
			}
			VerboseOMQueryLatencyDataBuffer value2 = new VerboseOMQueryLatencyDataBuffer
			{
				EventTime = e.LogTime.ToUniversalTime(),
				MachineName = e.MachineName,
				CorrelationId = correlationId,
				ApplicationId = guid,
				TotalQueryTimeMs = e.TotalQueryTimeMs,
				IMSProxyTimeMs = e.IMSProxyTimeMs,
				QPTimeMs = e.QPTimeMs,
				QueryTerms = e.QueryTerms,
				QPMachine = e.QPMachine,
				NumHitsRequested = e.NumHitsRequested
			};
			value.VerboseQueryTimings[correlationId.ToString()] = value2;
		});
	}

	private void onOMQueryBucketTimingsReceived(OMQueryBucketTimingsReceivedTraceEvent e)
	{
		AccessActiveBuffers(delegate(Dictionary<Guid, OMQueryLatencyDataBuffer> activeBuffers)
		{
			Guid guid = new Guid(e.ApplicationId);
			if (!activeBuffers.TryGetValue(guid, out var value))
			{
				value = new OMQueryLatencyDataBuffer
				{
					ApplicationId = guid
				};
				activeBuffers[guid] = value;
			}
			AggregatedOMQueryLatencyDataBuffer value2 = new AggregatedOMQueryLatencyDataBuffer
			{
				EventTime = e.LogTime.ToUniversalTime(),
				MachineName = e.MachineName,
				NumQueries = e.NumQueries,
				TotalQueryTimeMs = e.TotalQueryTimeMs,
				ApplicationType = e.ApplicationType,
				ResultPageUrl = e.ResultPageUrl,
				ImsFlow = e.ImsFlow,
				TenantId = e.TenantId,
				CustomTags = e.CustomTags
			};
			if (value.bucketedQueryTimings.Count == 0)
			{
				value.bucketedQueryTimings["buckets"] = new Dictionary<int, AggregatedOMQueryLatencyDataBuffer>();
			}
			Dictionary<int, AggregatedOMQueryLatencyDataBuffer> dictionary = value.bucketedQueryTimings["buckets"];
			if (dictionary != null)
			{
				int key = dictionary.Count + 1;
				dictionary.Add(key, value2);
			}
		});
	}
}
