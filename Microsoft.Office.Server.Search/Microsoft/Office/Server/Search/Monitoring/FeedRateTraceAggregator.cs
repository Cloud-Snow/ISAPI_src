using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.SFEvents;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Monitoring;

internal class FeedRateTraceAggregator : Microsoft.Office.Server.Search.Monitoring.QueryTraceAggregatorBase<MicrosoftOfficeServerSearchTraceEventParser, Microsoft.Office.Server.Search.Monitoring.FeedRateDataBuffer, Microsoft.Office.Server.Search.Monitoring.AggregatedFeedRateDataBuffer, Microsoft.Office.Server.Search.Monitoring.VerboseDummyFeedRateDataBuffer>
{
	private const string AggregatedFeedRateTableName = "Search_PerMinuteFeedRate";

	private readonly List<SPColumnDefinition> AggregatedFeedRateColumnCache = new List<SPColumnDefinition>();

	private IList<SPColumnDefinition> AggregatedFeedRateColumns
	{
		get
		{
			if (AggregatedFeedRateColumnCache.Count == 0)
			{
				AggregatedFeedRateColumnCache.Add(new SPColumnDefinition("ApplicationId", SqlDbType.UniqueIdentifier));
				AggregatedFeedRateColumnCache.Add(new SPColumnDefinition("FlowName", SqlDbType.NVarChar, 256));
				AggregatedFeedRateColumnCache.Add(new SPColumnDefinition("Upserts", SqlDbType.BigInt));
				AggregatedFeedRateColumnCache.Add(new SPColumnDefinition("FailedUpserts", SqlDbType.BigInt));
				AggregatedFeedRateColumnCache.Add(new SPColumnDefinition("Deletes", SqlDbType.BigInt));
				AggregatedFeedRateColumnCache.Add(new SPColumnDefinition("FailedDeletes", SqlDbType.BigInt));
				AggregatedFeedRateColumnCache.Add(new SPColumnDefinition("PartialUpdates", SqlDbType.BigInt));
				AggregatedFeedRateColumnCache.Add(new SPColumnDefinition("FailedPartialUpdates", SqlDbType.BigInt));
			}
			return AggregatedFeedRateColumnCache;
		}
	}

	protected override string QueryHealthMonitoringComponent => "FeedRate";

	public override void ProvisionSchema(ILoggingProvider persist)
	{
		if (persist == null)
		{
			throw new ArgumentNullException("persist");
		}
		persist.CreateTable("Search_PerMinuteFeedRate", AggregatedFeedRateColumns);
	}

	public override void Flush(ILoggingProvider persist)
	{
		if (persist == null)
		{
			throw new ArgumentNullException("persist");
		}
		Microsoft.Office.Server.Search.Monitoring.FeedRateDataBuffer feedRateDataBuffer = null;
		try
		{
			while ((feedRateDataBuffer = PopNextReadyBuffer()) != null)
			{
				DateTime eventTime = feedRateDataBuffer.EventTime;
				eventTime = new DateTime(eventTime.Year, eventTime.Month, eventTime.Day, eventTime.Hour, eventTime.Minute, 0, DateTimeKind.Utc);
				foreach (Microsoft.Office.Server.Search.Monitoring.AggregatedFeedRateDataBuffer value in feedRateDataBuffer.AggregatedQueryTimings.Values)
				{
					IList<SPColumnDefinition> aggregatedFeedRateColumnCache = AggregatedFeedRateColumnCache;
					object[] row = new object[8] { feedRateDataBuffer.ApplicationId, value.FlowName, value.Upserts, value.FailedUpserts, value.Deletes, value.FailedDeletes, value.PartialUpdates, value.FailedPartialUpdates };
					persist.WriteDataRowToServer("Search_PerMinuteFeedRate", aggregatedFeedRateColumnCache, eventTime, Environment.MachineName, row);
				}
				feedRateDataBuffer.AggregatedQueryTimings.Clear();
			}
		}
		catch (Exception)
		{
			if (feedRateDataBuffer != null)
			{
				PushBackReadyBuffer(feedRateDataBuffer);
			}
			throw;
		}
	}

	protected override void AttachParserEventHandlers(MicrosoftOfficeServerSearchTraceEventParser parser)
	{
		if (parser == null)
		{
			throw new ArgumentNullException("parser");
		}
		parser.Search_ItemsProcessedStats += OnSearch_ItemsProcessedStats;
	}

	private void OnSearch_ItemsProcessedStats(Search_ItemsProcessedStatsTraceEvent e)
	{
		AccessActiveBuffers(delegate(Dictionary<Guid, Microsoft.Office.Server.Search.Monitoring.FeedRateDataBuffer> activeBuffers)
		{
			Guid applicationId = e.ApplicationId;
			if (!activeBuffers.TryGetValue(applicationId, out var value))
			{
				Microsoft.Office.Server.Search.Monitoring.FeedRateDataBuffer feedRateDataBuffer = new Microsoft.Office.Server.Search.Monitoring.FeedRateDataBuffer
				{
					ApplicationId = applicationId
				};
				value = (activeBuffers[applicationId] = feedRateDataBuffer);
			}
			Microsoft.Office.Server.Search.Monitoring.AggregatedFeedRateDataBuffer value2 = null;
			string key = applicationId.ToString() + e.FlowName;
			if (!value.AggregatedQueryTimings.TryGetValue(key, out value2))
			{
				value2 = new Microsoft.Office.Server.Search.Monitoring.AggregatedFeedRateDataBuffer
				{
					ApplicationId = applicationId,
					FlowName = e.FlowName
				};
				value.AggregatedQueryTimings[key] = value2;
			}
			value2.Upserts += e.Upserts;
			value2.FailedUpserts += e.FailedUpserts;
			value2.Deletes += e.Deletes;
			value2.FailedDeletes += e.FailedDeletes;
			value2.PartialUpdates += e.PartialUpdates;
			value2.FailedPartialUpdates += e.FailedPartialUpdates;
		});
	}
}
