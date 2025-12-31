using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Monitoring;

internal class FlowLatencyDataBuffer : QueryDataBufferBase<Microsoft.Office.Server.Search.Monitoring.AggregatedFlowLatencyDataBuffer, Microsoft.Office.Server.Search.Monitoring.VerboseFlowLatencyDataBuffer>
{
	public List<Microsoft.Office.Server.Search.Monitoring.VerboseOperatorLatencyDataBuffer> VerboseOperatorLatencies = new List<Microsoft.Office.Server.Search.Monitoring.VerboseOperatorLatencyDataBuffer>();

	public override bool IsSizeGreaterThanThreshold
	{
		get
		{
			QueryHealthMonitoringSettings aggregatorSettings = TraceDiagnosticsProvider.GetAggregatorSettings(base.ApplicationId, "Overall");
			if (base.VerboseQueryTimings.Count > aggregatorSettings.BufferFlushThreshold || base.AggregatedQueryTimings.Count > aggregatorSettings.BufferFlushThreshold || VerboseOperatorLatencies.Count > aggregatorSettings.BufferFlushThreshold)
			{
				return true;
			}
			return false;
		}
	}
}
