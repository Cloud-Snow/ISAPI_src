using System.Collections.Generic;

namespace Microsoft.Office.Server.FeedCache;

internal sealed class FeedRange
{
	private Microsoft.Office.Server.FeedCache.FeedCacheEntity m_entity;

	private List<long> m_ticks;

	private Microsoft.Office.Server.FeedCache.LMTEntry m_lmtEntry;

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntity Entity => m_entity;

	internal List<long> Ticks => m_ticks;

	internal Microsoft.Office.Server.FeedCache.LMTEntry LMTntry => m_lmtEntry;

	internal FeedRange(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, IEnumerable<long> ticks, Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry)
	{
		m_entity = entity;
		m_ticks = new List<long>(ticks);
		m_lmtEntry = lmtEntry;
	}

	internal void Trim(long oldestTickToKeep)
	{
		int num = -1;
		checked
		{
			for (int i = 0; i < m_ticks.Count; i++)
			{
				if (m_ticks[i] < oldestTickToKeep)
				{
					num = i;
				}
			}
			if (num >= 0 && num < m_ticks.Count)
			{
				m_ticks.RemoveRange(num, m_ticks.Count - num);
			}
		}
	}
}
