using System;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicrofeedCacheUpdateAggregator : IDisposable
{
	private bool m_Disposed;

	private MicroBlogEntity m_cacheTarget;

	public SPMicrofeedCacheUpdateAggregator(MicroBlogEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		m_cacheTarget = entity;
	}

	protected virtual void OnDisposing()
	{
		if (m_cacheTarget != null && m_cacheTarget.NumCacheEntries > 0)
		{
			ULS.SendTraceTag(1975260u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedCacheUpdateAggregator Submitting {0} entries to cache", m_cacheTarget.NumCacheEntries);
			m_cacheTarget.SubmitCacheEntries();
		}
		m_Disposed = true;
	}

	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	protected virtual void Dispose(bool disposing)
	{
		if (!m_Disposed)
		{
			OnDisposing();
		}
	}
}
