using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.Office.Server.FeedCache;

internal sealed class FeedRangeCollection : IEnumerable<Microsoft.Office.Server.FeedCache.FeedRange>, IEnumerable
{
	private List<Microsoft.Office.Server.FeedCache.FeedRange> m_feedRanges;

	private List<KeyValuePair<long, long>> m_tickCounts;

	internal DateTime NewestTime { get; private set; }

	internal DateTime OldestTime { get; private set; }

	internal DateTime BackwardVisibilityLimit { get; set; }

	internal FeedRangeCollection()
	{
		m_feedRanges = new List<Microsoft.Office.Server.FeedCache.FeedRange>();
		m_tickCounts = new List<KeyValuePair<long, long>>();
	}

	internal void NewFeedRange(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, List<long> ticks, Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry)
	{
		if (ticks == null || ticks.Count < 1)
		{
			throw new ArgumentNullException("ticks");
		}
		long firstTick = ticks[0];
		int num = m_tickCounts.FindIndex((KeyValuePair<long, long> t) => t.Key == firstTick);
		if (num == -1)
		{
			m_tickCounts.Add(new KeyValuePair<long, long>(firstTick, 1L));
		}
		else
		{
			m_tickCounts[num] = new KeyValuePair<long, long>(m_tickCounts[num].Key, checked(m_tickCounts[num].Value + 1));
		}
		m_feedRanges.Add(new Microsoft.Office.Server.FeedCache.FeedRange(entity, ticks, lmtEntry));
	}

	internal void Optimize(DateTime newestTime, DateTime oldestTime)
	{
		NewestTime = newestTime;
		OldestTime = oldestTime;
		if (m_feedRanges.Count <= 20)
		{
			return;
		}
		checked
		{
			if (m_tickCounts[0].Value > 100)
			{
				if (m_feedRanges.Count > 100)
				{
					m_feedRanges.RemoveRange(100, m_feedRanges.Count - 100);
				}
				OldestTime = DateTime.MinValue;
				return;
			}
			long oldestTickToKeep = 0L;
			long num = 0L;
			for (int i = 0; i < m_tickCounts.Count && num + m_tickCounts[i].Value < 20; i++)
			{
				oldestTickToKeep = m_tickCounts[i].Key;
				num += m_tickCounts[i].Value;
			}
			foreach (Microsoft.Office.Server.FeedCache.FeedRange feedRange in m_feedRanges)
			{
				feedRange.Trim(oldestTickToKeep);
			}
			m_feedRanges.RemoveAll(EmptyFeed);
		}
	}

	private static bool EmptyFeed(Microsoft.Office.Server.FeedCache.FeedRange fr)
	{
		return fr.Ticks.Count == 0;
	}

	public IEnumerator<Microsoft.Office.Server.FeedCache.FeedRange> GetEnumerator()
	{
		if (m_feedRanges == null)
		{
			throw new InvalidOperationException();
		}
		return m_feedRanges.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		if (m_feedRanges == null)
		{
			throw new InvalidOperationException();
		}
		return m_feedRanges.GetEnumerator();
	}
}
