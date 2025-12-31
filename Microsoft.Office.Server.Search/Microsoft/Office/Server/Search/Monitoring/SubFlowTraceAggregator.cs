using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.SFEvents;
using Microsoft.Ceres.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Monitoring;

internal class SubFlowTraceAggregator : Microsoft.Office.Server.Search.Monitoring.QueryTraceAggregatorBase<MicrosoftOfficeServerSearchTraceEventParser, Microsoft.Office.Server.Search.Monitoring.SubFlowDataBuffer, Microsoft.Office.Server.Search.Monitoring.AggregatedSubFlowTimingDataBuffer, Microsoft.Office.Server.Search.Monitoring.VerboseSubFlowTimingDataBuffer>
{
	private const string SubFlowTimingsTableName = "Search_VerboseSubFlowTimings";

	private const string AggregatedSubFlowTimingsTableName = "Search_PerMinuteSubFlowTimings";

	private const string VerboseQuerySubFlowTimingsTableName = "Search_VerboseQuerySubFlowTimings";

	private const string AggregatedQuerySubFlowTimingsTableName = "Search_PerMinuteQuerySubFlowTimings";

	private string[] queryTableNames;

	private readonly List<SPColumnDefinition> SubFlowTimingsColumnCache = new List<SPColumnDefinition>();

	private readonly List<SPColumnDefinition> AggregatedSubFlowTimingsColumnCache = new List<SPColumnDefinition>();

	private readonly List<SPColumnDefinition> VerboseQuerySubFlowTimingsColumnCache = new List<SPColumnDefinition>();

	private readonly List<SPColumnDefinition> AggregatedQuerySubFlowTimingsColumnCache = new List<SPColumnDefinition>();

	private static ConcurrentDictionary<string, DateTime> pendingSubFlows = new ConcurrentDictionary<string, DateTime>();

	private Microsoft.Office.Server.Search.Monitoring.QueryTagTraceAggregator m_queryTagAggregator;

	private IList<SPColumnDefinition> SubFlowTimingsColumns
	{
		get
		{
			if (SubFlowTimingsColumnCache.Count == 0)
			{
				SubFlowTimingsColumnCache.Add(new SPColumnDefinition("ApplicationId", SqlDbType.UniqueIdentifier));
				SubFlowTimingsColumnCache.Add(new SPColumnDefinition("CorrelationId", SqlDbType.UniqueIdentifier));
				SubFlowTimingsColumnCache.Add(new SPColumnDefinition("TenantId", SqlDbType.UniqueIdentifier));
				SubFlowTimingsColumnCache.Add(new SPColumnDefinition("NodeName", SqlDbType.NVarChar, 256));
				SubFlowTimingsColumnCache.Add(new SPColumnDefinition("ParentFlow", SqlDbType.NVarChar, 256));
				SubFlowTimingsColumnCache.Add(new SPColumnDefinition("SubFlow", SqlDbType.NVarChar, 256));
				SubFlowTimingsColumnCache.Add(new SPColumnDefinition("FlowCategory", SqlDbType.NVarChar, 32));
				SubFlowTimingsColumnCache.Add(new SPColumnDefinition("SubFlowTimeMs", SqlDbType.Int));
				SubFlowTimingsColumnCache.Add(new SPColumnDefinition("ContentSourceId", SqlDbType.Int));
			}
			return SubFlowTimingsColumnCache;
		}
	}

	private IList<SPColumnDefinition> AggregatedSubFlowTimingsColumns
	{
		get
		{
			if (AggregatedSubFlowTimingsColumnCache.Count == 0)
			{
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("ApplicationId", SqlDbType.UniqueIdentifier));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("TenantId", SqlDbType.NVarChar, 1024));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("ApplicationType", SqlDbType.NVarChar, 1024));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("ResultPageUrl", SqlDbType.NVarChar, 4000));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("ImsFlow", SqlDbType.NVarChar, 1024));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("CustomTags", SqlDbType.NVarChar, 4000));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("NodeName", SqlDbType.NVarChar, 256));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("ParentFlow", SqlDbType.NVarChar, 256));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("SubFlow", SqlDbType.NVarChar, 256));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("FlowCategory", SqlDbType.NVarChar, 32));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("SubFlowTimeMs", SqlDbType.Int));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("NoOfExecutions", SqlDbType.Int));
				AggregatedSubFlowTimingsColumnCache.Add(new SPColumnDefinition("ContentSourceId", SqlDbType.Int));
			}
			return AggregatedSubFlowTimingsColumnCache;
		}
	}

	private IList<SPColumnDefinition> VerboseQuerySubFlowTimingsColumns
	{
		get
		{
			if (VerboseQuerySubFlowTimingsColumnCache.Count == 0)
			{
				VerboseQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("ApplicationId", SqlDbType.UniqueIdentifier));
				VerboseQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("CorrelationId", SqlDbType.UniqueIdentifier));
				VerboseQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("TenantId", SqlDbType.UniqueIdentifier));
				VerboseQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("NodeName", SqlDbType.NVarChar, 256));
				VerboseQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("ParentFlow", SqlDbType.NVarChar, 256));
				VerboseQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("SubFlow", SqlDbType.NVarChar, 256));
				VerboseQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("SubFlowTimeMs", SqlDbType.Int));
			}
			return VerboseQuerySubFlowTimingsColumnCache;
		}
	}

	private IList<SPColumnDefinition> AggregatedQuerySubFlowTimingsColumns
	{
		get
		{
			if (AggregatedQuerySubFlowTimingsColumnCache.Count == 0)
			{
				AggregatedQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("ApplicationId", SqlDbType.UniqueIdentifier));
				AggregatedQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("TenantId", SqlDbType.NVarChar, 1024));
				AggregatedQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("ApplicationType", SqlDbType.NVarChar, 1024));
				AggregatedQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("ResultPageUrl", SqlDbType.NVarChar, 4000));
				AggregatedQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("ImsFlow", SqlDbType.NVarChar, 1024));
				AggregatedQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("CustomTags", SqlDbType.NVarChar, 4000));
				AggregatedQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("NodeName", SqlDbType.NVarChar, 256));
				AggregatedQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("ParentFlow", SqlDbType.NVarChar, 256));
				AggregatedQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("SubFlow", SqlDbType.NVarChar, 256));
				AggregatedQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("SubFlowTimeMs", SqlDbType.Int));
				AggregatedQuerySubFlowTimingsColumnCache.Add(new SPColumnDefinition("NoOfExecutions", SqlDbType.Int));
			}
			return AggregatedQuerySubFlowTimingsColumnCache;
		}
	}

	protected override string QueryHealthMonitoringComponent => "SubFlow";

	protected override string[] QueryTableNames
	{
		get
		{
			if (queryTableNames == null)
			{
				queryTableNames = new string[2] { "Search_VerboseQuerySubFlowTimings", "Search_PerMinuteQuerySubFlowTimings" };
			}
			return queryTableNames;
		}
	}

	public SubFlowTraceAggregator(Microsoft.Office.Server.Search.Monitoring.QueryTagTraceAggregator queryTagAggregator)
	{
		m_queryTagAggregator = queryTagAggregator;
	}

	public override void ProvisionSchema(ILoggingProvider persist)
	{
		persist.CreateTable("Search_VerboseSubFlowTimings", SubFlowTimingsColumns);
		persist.CreateTable("Search_PerMinuteSubFlowTimings", AggregatedSubFlowTimingsColumns);
		persist.CreateTable("Search_VerboseQuerySubFlowTimings", VerboseQuerySubFlowTimingsColumns);
		persist.CreateTable("Search_PerMinuteQuerySubFlowTimings", AggregatedQuerySubFlowTimingsColumns);
	}

	public override void Flush(ILoggingProvider persist)
	{
		Microsoft.Office.Server.Search.Monitoring.SubFlowDataBuffer subFlowDataBuffer = null;
		try
		{
			while ((subFlowDataBuffer = PopNextReadyBuffer()) != null)
			{
				DateTime eventTime = subFlowDataBuffer.EventTime;
				eventTime = new DateTime(eventTime.Year, eventTime.Month, eventTime.Day, eventTime.Hour, eventTime.Minute, 0, DateTimeKind.Utc);
				foreach (Microsoft.Office.Server.Search.Monitoring.AggregatedSubFlowTimingDataBuffer value in subFlowDataBuffer.AggregatedQueryTimings.Values)
				{
					string tableName;
					IList<SPColumnDefinition> columns;
					object[] row;
					if (value.FlowCategory.Equals("QueryProcessing", StringComparison.OrdinalIgnoreCase))
					{
						tableName = "Search_PerMinuteQuerySubFlowTimings";
						columns = AggregatedQuerySubFlowTimingsColumnCache;
						row = new object[11]
						{
							subFlowDataBuffer.ApplicationId,
							((object)value.TenantId) ?? ((object)DBNull.Value),
							((object)value.ApplicationType) ?? ((object)DBNull.Value),
							((object)value.ResultPageUrl) ?? ((object)DBNull.Value),
							((object)value.ImsFlow) ?? ((object)DBNull.Value),
							((object)value.CustomTags) ?? ((object)DBNull.Value),
							value.NodeName,
							value.ParentFlow,
							value.SubFlow,
							value.SubFlowTimeMs,
							value.NoOfExecutions
						};
					}
					else
					{
						tableName = "Search_PerMinuteSubFlowTimings";
						columns = AggregatedSubFlowTimingsColumnCache;
						row = new object[13]
						{
							subFlowDataBuffer.ApplicationId,
							((object)value.TenantId) ?? ((object)DBNull.Value),
							((object)value.ApplicationType) ?? ((object)DBNull.Value),
							((object)value.ResultPageUrl) ?? ((object)DBNull.Value),
							((object)value.ImsFlow) ?? ((object)DBNull.Value),
							((object)value.CustomTags) ?? ((object)DBNull.Value),
							value.NodeName,
							value.ParentFlow,
							value.SubFlow,
							value.FlowCategory,
							value.SubFlowTimeMs,
							value.NoOfExecutions,
							value.ContentSource
						};
					}
					if (value.FlowCategory.Equals("ContentProcessing", StringComparison.OrdinalIgnoreCase))
					{
						ULS.SendTraceTag(7979232u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Medium, "SubFlowTimings - SubFlow: {0}, ParentFlow: {1}, TimeMS: {2}, NoOfExecutions: {3}, ContentSource: {4}", value.SubFlow, value.ParentFlow, value.SubFlowTimeMs, value.NoOfExecutions, value.ContentSource);
					}
					persist.WriteDataRowToServer(tableName, columns, eventTime, value.MachineName, row);
				}
				subFlowDataBuffer.AggregatedQueryTimings.Clear();
				foreach (Microsoft.Office.Server.Search.Monitoring.VerboseSubFlowTimingDataBuffer value2 in subFlowDataBuffer.VerboseQueryTimings.Values)
				{
					eventTime = value2.EventTime;
					eventTime = new DateTime(eventTime.Year, eventTime.Month, eventTime.Day, eventTime.Hour, eventTime.Minute, 0, DateTimeKind.Utc);
					string tableName2;
					IList<SPColumnDefinition> columns2;
					object[] row2;
					if (value2.FlowCategory.Equals("QueryProcessing", StringComparison.OrdinalIgnoreCase))
					{
						tableName2 = "Search_VerboseQuerySubFlowTimings";
						columns2 = VerboseQuerySubFlowTimingsColumnCache;
						row2 = new object[7] { subFlowDataBuffer.ApplicationId, value2.CorrelationId, value2.TenantId, value2.NodeName, value2.ParentFlow, value2.SubFlow, value2.SubFlowTimeMs };
					}
					else
					{
						tableName2 = "Search_VerboseSubFlowTimings";
						columns2 = SubFlowTimingsColumnCache;
						row2 = new object[9] { subFlowDataBuffer.ApplicationId, value2.CorrelationId, value2.TenantId, value2.NodeName, value2.ParentFlow, value2.SubFlow, value2.FlowCategory, value2.SubFlowTimeMs, value2.ContentSource };
					}
					persist.WriteDataRowToServer(tableName2, columns2, eventTime, value2.MachineName, row2);
				}
				subFlowDataBuffer.VerboseQueryTimings.Clear();
			}
		}
		catch (Exception)
		{
			if (subFlowDataBuffer != null)
			{
				PushBackReadyBuffer(subFlowDataBuffer);
			}
			throw;
		}
	}

	protected override void AttachParserEventHandlers(MicrosoftOfficeServerSearchTraceEventParser parser)
	{
		parser.SubFlowStarted += OnSubFlowStarted;
		parser.SubFlowDone += OnSubFlowDone;
	}

	private void OnSubFlowStarted(SubFlowStartedTraceEvent e)
	{
		pendingSubFlows.GetOrAdd(GetPendingSubFlowKey(e.CorrelationId, e.SubFlow), e.StartTimeStamp);
	}

	private void OnSubFlowDone(SubFlowDoneTraceEvent e)
	{
		int subFlowTime = 0;
		string pendingSubFlowKey = GetPendingSubFlowKey(e.CorrelationId, e.SubFlow);
		if (!pendingSubFlows.ContainsKey(pendingSubFlowKey))
		{
			return;
		}
		TimeSpan timeSpan = e.DoneTimeStamp - pendingSubFlows[pendingSubFlowKey];
		if (timeSpan.TotalMilliseconds < 2147483647.0)
		{
			subFlowTime = Convert.ToInt32(timeSpan.TotalMilliseconds);
		}
		else
		{
			subFlowTime = int.MaxValue;
		}
		pendingSubFlows.TryRemove(pendingSubFlowKey, out var _);
		AccessActiveBuffers(delegate(Dictionary<Guid, Microsoft.Office.Server.Search.Monitoring.SubFlowDataBuffer> activeBuffers)
		{
			Guid applicationId = e.ApplicationId;
			Guid correlationId = e.CorrelationId;
			Guid tenantId = e.TenantId;
			if (!activeBuffers.TryGetValue(applicationId, out var value2))
			{
				Microsoft.Office.Server.Search.Monitoring.SubFlowDataBuffer subFlowDataBuffer = new Microsoft.Office.Server.Search.Monitoring.SubFlowDataBuffer
				{
					ApplicationId = applicationId
				};
				value2 = (activeBuffers[applicationId] = subFlowDataBuffer);
			}
			Microsoft.Office.Server.Search.Monitoring.AggregatedSubFlowTimingDataBuffer value3 = null;
			Microsoft.Office.Server.Search.Monitoring.QueryHealthMonitoringSettingsWrapper queryHealthMonitoringSettingsWrapper = new Microsoft.Office.Server.Search.Monitoring.QueryHealthMonitoringSettingsWrapper(TraceDiagnosticsProvider.GetAggregatorSettings(applicationId, QueryHealthMonitoringComponent));
			Microsoft.Office.Server.Search.Monitoring.VerboseQueryTagDataBuffer verboseBuffer = m_queryTagAggregator.GetVerboseBuffer(applicationId, correlationId);
			string text = applicationId.ToString();
			if (verboseBuffer != null && queryHealthMonitoringSettingsWrapper != null)
			{
				text = queryHealthMonitoringSettingsWrapper.GetAggregatedBufferKey(verboseBuffer);
			}
			text = string.Join(";", text, e.MachineName, e.NodeName, e.ParentFlow, e.SubFlow, e.ContentSource.ToString());
			if (!value2.AggregatedQueryTimings.TryGetValue(text, out value3))
			{
				value3 = new Microsoft.Office.Server.Search.Monitoring.AggregatedSubFlowTimingDataBuffer
				{
					ApplicationId = applicationId
				};
				if (verboseBuffer != null && queryHealthMonitoringSettingsWrapper != null)
				{
					value3.TenantId = queryHealthMonitoringSettingsWrapper.GetTenantId(verboseBuffer);
					value3.ApplicationType = queryHealthMonitoringSettingsWrapper.GetApplicationType(verboseBuffer);
					value3.ResultPageUrl = queryHealthMonitoringSettingsWrapper.GetResultPageUrl(verboseBuffer);
					value3.ImsFlow = queryHealthMonitoringSettingsWrapper.GetImsFlow(verboseBuffer);
					value3.CustomTags = queryHealthMonitoringSettingsWrapper.GetCustomTags(verboseBuffer);
				}
				value3.MachineName = e.MachineName;
				value3.NodeName = e.NodeName;
				value3.ParentFlow = e.ParentFlow;
				value3.SubFlow = e.SubFlow;
				value3.FlowCategory = e.FlowCategory;
				value3.ContentSource = e.ContentSource;
				value2.AggregatedQueryTimings[text] = value3;
			}
			value3.SubFlowTimeMs += subFlowTime;
			value3.NoOfExecutions++;
			if ((TraceDiagnosticsProvider.IsVerboseSubFlowTimingEnabled(applicationId) && e.FlowCategory == "ContentProcessing") || TraceDiagnosticsProvider.IsVerboseQueryMonitoringEnabled(applicationId) || queryHealthMonitoringSettingsWrapper.ShouldLogVerboseQuery(verboseBuffer, subFlowTime))
			{
				bool flag = true;
				if (e.FlowCategory.Equals("QueryProcessing", StringComparison.OrdinalIgnoreCase))
				{
					HashSet<string> subFlowLoggingCategories = TraceDiagnosticsProvider.GetSubFlowLoggingCategories(applicationId);
					if (subFlowLoggingCategories != null && subFlowLoggingCategories.Count > 0)
					{
						flag = subFlowLoggingCategories.Contains(e.SubFlow);
					}
				}
				if (flag)
				{
					Microsoft.Office.Server.Search.Monitoring.VerboseSubFlowTimingDataBuffer verboseSubFlowTimingDataBuffer = new Microsoft.Office.Server.Search.Monitoring.VerboseSubFlowTimingDataBuffer
					{
						ApplicationId = applicationId,
						CorrelationId = correlationId,
						TenantId = tenantId,
						MachineName = e.MachineName,
						NodeName = e.NodeName,
						ParentFlow = e.ParentFlow,
						SubFlow = e.SubFlow,
						FlowCategory = e.FlowCategory,
						SubFlowTimeMs = subFlowTime
					};
					value2.VerboseQueryTimings[correlationId.ToString() + verboseSubFlowTimingDataBuffer.ParentFlow + verboseSubFlowTimingDataBuffer.SubFlow] = verboseSubFlowTimingDataBuffer;
				}
			}
		});
	}

	private string GetPendingSubFlowKey(Guid correlationId, string subFlowName)
	{
		return (correlationId.ToString() + subFlowName) ?? string.Empty;
	}
}
