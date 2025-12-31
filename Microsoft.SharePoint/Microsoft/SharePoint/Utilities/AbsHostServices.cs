using System;
using System.IO;
using AbsBlobStore;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Utilities;

internal class AbsHostServices
{
	public static object Instance => null;

	public object TheConfig => null;

	public byte[] HostRuntimeConfigLocatorBytes => null;

	static AbsHostServices()
	{
	}

	private AbsHostServices()
	{
	}

	public void WriteConciseLogTag(uint tagId, object metrics)
	{
	}

	public void WriteMetricDataPerformanceCounter(object metricType, long value, long threshold)
	{
	}

	public void StartLoggingCorrelationId(Guid id)
	{
		ULS.CorrelationStart(id);
	}

	public void EndLoggingCorrelationId()
	{
		ULS.CorrelationEnd();
	}

	public Stream AllocateTemporaryStream(int initialCapacity)
	{
		return SPUtility.CreateCoordinatedStreamBuffer(initialCapacity);
	}

	internal static AbsBlobStoreInfo GetCurrentContentAbsStore()
	{
		return null;
	}

	public Tuple<object, object> GetHostContainers()
	{
		return null;
	}

	internal static AbsMetricsProvider CreateAbsMetricsProvider(Guid requestId, string partionKey)
	{
		return new AbsMetricsProvider();
	}
}
