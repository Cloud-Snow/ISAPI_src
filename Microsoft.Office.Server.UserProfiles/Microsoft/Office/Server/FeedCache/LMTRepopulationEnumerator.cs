using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.Office.Server.FeedCache;

internal class LMTRepopulationEnumerator : Microsoft.Office.Server.FeedCache.IFeedCacheLMTRepopulationEnumerator, IEnumerator<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>>, IDisposable, IEnumerator
{
	private Microsoft.Office.Server.FeedCache.IFeedCacheLMTRepopulationEnumerator m_currentEnumerator;

	private TimeSpan m_cacheLMTTTL;

	private Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus m_status;

	private bool m_fullRepopulation;

	private DateTime m_lastSuccessfullRunTime;

	Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus Microsoft.Office.Server.FeedCache.IFeedCacheLMTRepopulationEnumerator.Status
	{
		get
		{
			return m_status;
		}
		set
		{
			m_status = value;
		}
	}

	object IEnumerator.Current => ((IEnumerator<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>>)this).Current;

	KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry> IEnumerator<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>>.Current
	{
		get
		{
			if (m_currentEnumerator == null)
			{
				throw new InvalidOperationException();
			}
			return m_currentEnumerator.Current;
		}
	}

	internal LMTRepopulationEnumerator(TimeSpan currentCacheLMTTTL, Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus oldStatus, bool fullRepopulation, DateTime lastSuccessfullRunTime)
	{
		m_cacheLMTTTL = currentCacheLMTTTL;
		m_fullRepopulation = fullRepopulation;
		m_lastSuccessfullRunTime = lastSuccessfullRunTime;
		if (oldStatus == null || oldStatus.IsFullRepopulation != fullRepopulation)
		{
			m_status = new Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus(m_cacheLMTTTL, fullRepopulation, lastSuccessfullRunTime);
		}
		else
		{
			m_status = oldStatus;
		}
		LoadCurrentEnumerator();
	}

	bool IEnumerator.MoveNext()
	{
		return MoveNextEntry();
	}

	private bool MoveNextEntry()
	{
		if (m_currentEnumerator != null && m_currentEnumerator.MoveNext())
		{
			return true;
		}
		if (MoveNextDelegate())
		{
			return MoveNextEntry();
		}
		return false;
	}

	private bool MoveNextDelegate()
	{
		checked
		{
			do
			{
				m_status.CurrentDelegateIndex++;
				if (LoadCurrentEnumerator())
				{
					return true;
				}
			}
			while (m_status.CurrentDelegateIndex < Microsoft.Office.Server.FeedCache.FeedCacheRepopulation.s_lmtRepopulationDelegates.GetInvocationList().Length);
			return false;
		}
	}

	private bool LoadCurrentEnumerator()
	{
		m_currentEnumerator = null;
		if (m_status.CurrentDelegateIndex >= Microsoft.Office.Server.FeedCache.FeedCacheRepopulation.s_lmtRepopulationDelegates.GetInvocationList().Length)
		{
			return false;
		}
		Microsoft.Office.Server.FeedCache.GetLastModifiedTimes getLastModifiedTimes = Microsoft.Office.Server.FeedCache.FeedCacheRepopulation.s_lmtRepopulationDelegates.GetInvocationList()[m_status.CurrentDelegateIndex] as Microsoft.Office.Server.FeedCache.GetLastModifiedTimes;
		Microsoft.Office.Server.FeedCache.IFeedCacheLMTRepopulationCollection feedCacheLMTRepopulationCollection = getLastModifiedTimes(m_status);
		if (feedCacheLMTRepopulationCollection != null)
		{
			m_currentEnumerator = feedCacheLMTRepopulationCollection.GetEnumerator();
		}
		return m_currentEnumerator != null;
	}

	void IEnumerator.Reset()
	{
		if (m_currentEnumerator != null)
		{
			m_currentEnumerator.Reset();
		}
		m_currentEnumerator = null;
		m_status = new Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus(m_cacheLMTTTL, m_fullRepopulation, m_lastSuccessfullRunTime);
	}

	public void Dispose()
	{
		((IEnumerator)this).Reset();
	}
}
