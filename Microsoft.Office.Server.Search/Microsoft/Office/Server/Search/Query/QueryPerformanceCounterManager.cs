using System;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Query;

internal class QueryPerformanceCounterManager
{
	public const int LongTimeoutMultiple = 4;

	private ULSPerfmonInstance m_perfmonInstance;

	private string m_searchApplicationName = string.Empty;

	private bool m_initialized;

	private object m_intializeLock = new object();

	private static PCID[] m_Counters = new PCID[14]
	{
		PCID.QueryLoadBalancerSuccesses,
		PCID.QueryLoadBalancerErrors,
		PCID.QueryLoadBalancerRetries,
		PCID.QueryLoadBalancerTimeouts,
		PCID.QueryDirectProbeFailures,
		PCID.QueryDirectProbeTimeouts,
		PCID.QueryDirectProbeLongTimeouts,
		PCID.QueryDirectProbeAndExecuteFailures,
		PCID.QueryDirectProbeLongTimeoutAndExecuteFailures,
		PCID.QueryClientFailures,
		PCID.QueryNetworkFailures,
		PCID.QueryServerFailures,
		PCID.QueryConsecutiveFailures,
		PCID.QuerySlowChannelCreations
	};

	internal QueryPerformanceCounterManager(string searchApplicationName)
	{
		m_perfmonInstance = null;
		m_searchApplicationName = searchApplicationName;
		Initialize();
	}

	internal void Initialize()
	{
		lock (m_intializeLock)
		{
			if (m_initialized)
			{
				return;
			}
			try
			{
				ULS.SendTraceTag(5271586u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Creating query performance counters for application name {0}", m_searchApplicationName ?? "(null)");
				if (!string.IsNullOrEmpty(m_searchApplicationName))
				{
					m_perfmonInstance = new ULSPerfmonInstance(POID.MssQueryProcessor_Obj, m_searchApplicationName);
					PCID[] counters = m_Counters;
					foreach (PCID pcid in counters)
					{
						m_perfmonInstance.PerfmonSet(pcid, 0L);
					}
					m_initialized = true;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1978448u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Exception while trying to create query performance counters: {0}", ex.ToString());
			}
		}
	}

	internal void QueryDone(bool querySuccess, int retryCount, int timeoutCount)
	{
		if (querySuccess)
		{
			IncrementCounter(PCID.QueryLoadBalancerSuccesses);
		}
		else
		{
			IncrementCounter(PCID.QueryLoadBalancerErrors);
		}
		IncrementCounter(PCID.QueryLoadBalancerRetries, retryCount);
		IncrementCounter(PCID.QueryLoadBalancerTimeouts, timeoutCount);
	}

	internal void QueryDirectProbeAndExecuteDone(Microsoft.Office.Server.Search.Query.CallAndProbeState probeState, Microsoft.Office.Server.Search.Query.CallAndProbeState callState)
	{
		if (probeState == Microsoft.Office.Server.Search.Query.CallAndProbeState.Suceeded || probeState == Microsoft.Office.Server.Search.Query.CallAndProbeState.NotYetRun)
		{
			return;
		}
		IncrementCounter(PCID.QueryDirectProbeFailures);
		switch (probeState)
		{
		case Microsoft.Office.Server.Search.Query.CallAndProbeState.Timeout:
			IncrementCounter(PCID.QueryDirectProbeTimeouts);
			break;
		case Microsoft.Office.Server.Search.Query.CallAndProbeState.LongTimeout:
			IncrementCounter(PCID.QueryDirectProbeLongTimeouts);
			IncrementCounter(PCID.QueryDirectProbeTimeouts);
			break;
		}
		if (callState != Microsoft.Office.Server.Search.Query.CallAndProbeState.Suceeded)
		{
			IncrementCounter(PCID.QueryDirectProbeAndExecuteFailures);
			if (probeState == Microsoft.Office.Server.Search.Query.CallAndProbeState.LongTimeout)
			{
				IncrementCounter(PCID.QueryDirectProbeLongTimeoutAndExecuteFailures);
			}
		}
	}

	internal void RecordFailure(Microsoft.Office.Server.Search.Query.FailureCategory failureCategory, bool consecutiveEndpointFailure)
	{
		switch (failureCategory)
		{
		case Microsoft.Office.Server.Search.Query.FailureCategory.ClientFailure:
			IncrementCounter(PCID.QueryClientFailures);
			break;
		case Microsoft.Office.Server.Search.Query.FailureCategory.NetworkFailure:
			IncrementCounter(PCID.QueryNetworkFailures);
			break;
		case Microsoft.Office.Server.Search.Query.FailureCategory.ServerFailure:
			IncrementCounter(PCID.QueryServerFailures);
			break;
		case Microsoft.Office.Server.Search.Query.FailureCategory.ChannelFailure:
			IncrementCounter(PCID.QuerySlowChannelCreations);
			break;
		}
		if (consecutiveEndpointFailure)
		{
			IncrementCounter(PCID.QueryConsecutiveFailures);
		}
	}

	private void IncrementCounter(PCID counter)
	{
		IncrementCounter(counter, 1);
	}

	private void DecrementCounter(PCID counter)
	{
		IncrementCounter(counter, -1);
	}

	private void IncrementCounter(PCID counter, int value)
	{
		if (m_initialized)
		{
			try
			{
				m_perfmonInstance.PerfmonIncrement(counter, value);
			}
			catch (Exception)
			{
			}
		}
	}

	private void SetCounter(PCID counter, int value)
	{
		if (m_initialized)
		{
			try
			{
				m_perfmonInstance.PerfmonSet(counter, value);
			}
			catch (Exception)
			{
			}
		}
	}
}
