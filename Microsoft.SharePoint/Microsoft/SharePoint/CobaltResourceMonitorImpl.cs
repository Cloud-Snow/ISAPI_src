using System;
using System.Linq;
using Cobalt;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class CobaltResourceMonitorImpl : ResourceMonitor
{
	private IDisposable _disposableScope;

	private SPMonitoredScope _scope;

	public override ulong WallClockTimeInMsec
	{
		get
		{
			SPExecutionTimeCounter sPExecutionTimeCounter = ((_scope != null) ? _scope.GetMonitor<SPExecutionTimeCounter>() : null);
			if (sPExecutionTimeCounter == null)
			{
				return 0uL;
			}
			return Convert.ToUInt64(sPExecutionTimeCounter.ElapsedTime.TotalMilliseconds);
		}
	}

	public override ulong SqlTimeInMsec => (ulong)(((_scope != null) ? _scope.GetMonitor<SPSqlQueryCounter>() : null)?.TotalDuration ?? 0);

	public override ulong CpuTimeInMsec
	{
		get
		{
			SPCPUCycleCounter sPCPUCycleCounter = ((_scope != null) ? _scope.GetMonitor<SPCPUCycleCounter>() : null);
			if (sPCPUCycleCounter == null)
			{
				return 0uL;
			}
			return Convert.ToUInt64(sPCPUCycleCounter.ValueInMS);
		}
	}

	public override ulong ManagedBytes => (ulong)(((_scope != null) ? _scope.GetMonitor<SPMemoryCounter>() : null)?.ManagedBytes ?? 0);

	public override ulong ManagedLohBytes => (ulong)(((_scope != null) ? _scope.GetMonitor<SPMemoryCounter>() : null)?.ManagedBytesLOH ?? 0);

	public override ulong NativeBytes => (ulong)(((_scope != null) ? _scope.GetMonitor<SPMemoryCounter>() : null)?.NativeBytes ?? 0);

	public override uint LogicalSqlReads
	{
		get
		{
			SPSqlQueryCounter sPSqlQueryCounter = ((_scope != null) ? _scope.GetMonitor<SPSqlQueryCounter>() : null);
			return (uint)sPSqlQueryCounter.SqlQueries.Sum((SqlQueryData data) => data.NumLogicalReads);
		}
	}

	public CobaltResourceMonitorImpl(uint tagid, string scopeName)
	{
		_disposableScope = SPMonitoredScopeFactory.Create(tagid, ULSCat.msoulscat_WSS_Cobalt, SPMonitoredScope.TraceSeverityToULSTraceSeverity(TraceSeverity.Medium), scopeName, new SPExecutionTimeCounter(), new SPSqlQueryCounter(), new SPCPUCycleCounter(), new SPMemoryCounter());
		_scope = _disposableScope as SPMonitoredScope;
	}

	public CobaltResourceMonitorImpl(SPMonitoredScope monitoredScope, bool disposeMonitoredScope)
	{
		_scope = monitoredScope;
		_disposableScope = (disposeMonitoredScope ? monitoredScope : null);
	}

	public override void Dispose()
	{
		if (_disposableScope != null)
		{
			if (_disposableScope != null)
			{
				_disposableScope.Dispose();
			}
			_disposableScope = null;
			_scope = null;
		}
	}
}
