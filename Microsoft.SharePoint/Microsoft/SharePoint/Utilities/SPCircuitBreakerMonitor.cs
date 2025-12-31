using System;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Utilities;

internal sealed class SPCircuitBreakerMonitor : ISPScopedPerformanceMonitor, IDisposable, ISPPerformanceMonitor
{
	private readonly int _startStatus;

	string ISPPerformanceMonitor.Name => "Circuit Breaker Request Status";

	string ISPPerformanceMonitor.Description => "Circuit Breaker Request Status";

	object ISPPerformanceMonitor.Value
	{
		get
		{
			SPRotationStatus rotationStatus = SPCircuitBreakerClient.GetRotationStatus();
			return new Tuple<int, int>(_startStatus, rotationStatus.ToInt32());
		}
	}

	bool ISPPerformanceMonitor.ValueIsExcessive => false;

	public SPCircuitBreakerMonitor()
	{
		_startStatus = SPCircuitBreakerClient.GetRotationStatus().ToInt32();
	}

	string ISPPerformanceMonitor.RenderValueForWeb()
	{
		return "";
	}

	void IDisposable.Dispose()
	{
	}
}
