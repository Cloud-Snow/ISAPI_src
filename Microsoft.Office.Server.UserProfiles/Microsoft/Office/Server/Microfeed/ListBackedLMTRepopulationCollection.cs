using Microsoft.Office.Server.FeedCache;

namespace Microsoft.Office.Server.Microfeed;

internal class ListBackedLMTRepopulationCollection : Microsoft.Office.Server.FeedCache.IFeedCacheLMTRepopulationCollection
{
	private Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus m_listBackedLMTRepopulationStatus;

	internal ListBackedLMTRepopulationCollection(Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus status)
	{
		m_listBackedLMTRepopulationStatus = status;
	}

	Microsoft.Office.Server.FeedCache.IFeedCacheLMTRepopulationEnumerator Microsoft.Office.Server.FeedCache.IFeedCacheLMTRepopulationCollection.GetEnumerator()
	{
		return new Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationEnumerator(m_listBackedLMTRepopulationStatus);
	}
}
