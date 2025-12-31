using System;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.DistributedCaching.Utilities;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicroblogUsageMonitoredScope : SPMonitoredScope
{
	private bool m_topLevelMicroblogScope;

	private Microsoft.Office.Server.Microfeed.SPMicroblogUsageField m_durationFieldName;

	private Microsoft.Office.Server.Microfeed.SPMicroblogUsageEntry m_telemetryEntry;

	private bool m_disposeCalled;

	private SPSqlQueryCounter m_sqlQueryCounter;

	private SPDistributedCacheCounter m_distributedCacheCounter;

	internal Microsoft.Office.Server.Microfeed.SPMicroblogUsageEntry TelemetryEntry
	{
		get
		{
			if (m_telemetryEntry == null)
			{
				m_telemetryEntry = SPThreadContext.GetWithoutCreating<Microsoft.Office.Server.Microfeed.SPMicroblogUsageEntry>();
			}
			return m_telemetryEntry;
		}
	}

	internal SPMicroblogUsageMonitoredScope(string name)
		: this(name, null)
	{
	}

	internal SPMicroblogUsageMonitoredScope(string name, Microsoft.Office.Server.Microfeed.SPMicroblogUsageField durationFieldName)
		: base(name, TraceSeverity.Medium, new SPExecutionTimeCounter(5000u))
	{
		ULS.SendTraceTag(2130692u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroblogTelemetryMonitoredScope");
		m_durationFieldName = durationFieldName;
		if (TelemetryEntry == null)
		{
			m_topLevelMicroblogScope = true;
			InitializeTelemetryEntryInContext();
			m_sqlQueryCounter = new SPSqlQueryCounter(500);
			AddMonitor(m_sqlQueryCounter);
			m_distributedCacheCounter = new SPDistributedCacheCounter(1000);
			AddMonitor(m_distributedCacheCounter);
		}
	}

	private void InitializeTelemetryEntryInContext()
	{
		m_telemetryEntry = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageEntry();
		SPThreadContext.Set(m_telemetryEntry);
	}

	private void ClearTelemetryEntryInContext()
	{
		ULS.SendTraceTag(2130693u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroblogTelemetryMonitoredScope.ClearTelemetryEntryInContext: Clearing telemetry entry from context");
		SPThreadContext.Set<Microsoft.Office.Server.Microfeed.SPMicroblogUsageEntry>(null);
		m_telemetryEntry = null;
	}

	protected override void OnDisposing()
	{
		ULS.SendTraceTag(2130694u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Closing MicroblogTelemetryMonitoredScope");
		checked
		{
			try
			{
				if (m_disposeCalled)
				{
					ULS.SendTraceTag(2130695u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroblogTelemetryMonitoredScope.Dispose has been called earlier, return now");
				}
				else
				{
					if (TelemetryEntry == null)
					{
						return;
					}
					if (m_topLevelMicroblogScope)
					{
						ULS.SendTraceTag(2130696u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroblogTelemetryMonitoredScope.OnDisposing: Adding top level scope information");
						TelemetryEntry.TopScopeName = ((base.Name.Length <= 256) ? base.Name : base.Name.Substring(0, 256));
						SPExecutionTimeCounter monitor = GetMonitor<SPExecutionTimeCounter>();
						TelemetryEntry.TotalDuration = Convert.ToInt64(monitor.Value, CultureInfo.InvariantCulture);
						if (m_sqlQueryCounter != null)
						{
							TelemetryEntry.SQLQuery_Count = m_sqlQueryCounter.TotalQueryCount;
							TelemetryEntry.SQLQuery_Duration = m_sqlQueryCounter.TotalDuration;
							m_sqlQueryCounter.Dispose();
							m_sqlQueryCounter = null;
						}
						if (m_distributedCacheCounter != null)
						{
							TelemetryEntry.DistributedCache_ReadWrite_Count = Convert.ToInt32(m_distributedCacheCounter.TotalReads + m_distributedCacheCounter.TotalWrites);
							TelemetryEntry.DistributedCache_ReadWrite_Duration = Convert.ToInt64(m_distributedCacheCounter.TotalReadDuration + m_distributedCacheCounter.TotalWriteDuration);
							m_distributedCacheCounter.Dispose();
							m_distributedCacheCounter = null;
						}
						Microsoft.Office.Server.Microfeed.SPMicroblogUsageLogger.LogMicroblogUsage(TelemetryEntry);
						ClearTelemetryEntryInContext();
					}
					else if (m_durationFieldName != null)
					{
						ULS.SendTraceTag(2130697u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroblogTelemetryMonitoredScope.OnDisposing: Adding duration info for non-top level scope with duration field");
						ISPScopedPerformanceMonitor monitor2 = GetMonitor<SPExecutionTimeCounter>();
						long value = Convert.ToInt64(monitor2.Value, CultureInfo.InvariantCulture);
						TelemetryEntry.AddDurationFieldValue(m_durationFieldName, value);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2130698u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Could not log telemetry data. Exception: {0}", ex.ToString());
			}
			finally
			{
				m_disposeCalled = true;
				base.OnDisposing();
			}
		}
	}
}
