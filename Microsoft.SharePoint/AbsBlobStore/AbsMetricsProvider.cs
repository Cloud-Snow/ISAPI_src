using System;

namespace AbsBlobStore;

internal class AbsMetricsProvider : IDisposable
{
	public long GetBlobsElapsedTime;

	public long WriteBlobsElapsedTime;

	public long GetBlobsCount;

	public long WriteBlobsCount;

	public long CancelledNearReadCount;

	public static AbsMetricsProvider GetRequestMetrics(Guid CorrelationId)
	{
		return null;
	}

	public void Dispose()
	{
	}
}
