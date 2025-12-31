using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.ActivityFeed;

internal class PivotSwitch
{
	private Dictionary<long, Dictionary<string, Microsoft.Office.Server.ActivityFeed.DeDupeList>> m_eventsPerOwnerPerType;

	internal Dictionary<long, Dictionary<string, Microsoft.Office.Server.ActivityFeed.DeDupeList>> EventsPerOwnerPerType => m_eventsPerOwnerPerType;

	internal PivotSwitch()
	{
		m_eventsPerOwnerPerType = new Dictionary<long, Dictionary<string, Microsoft.Office.Server.ActivityFeed.DeDupeList>>();
	}

	internal void Add(ActivityEvent ae, string typeName, string changeKey, string addKey, string removeKey)
	{
		Dictionary<string, Microsoft.Office.Server.ActivityFeed.DeDupeList> value = null;
		if (!m_eventsPerOwnerPerType.TryGetValue(ae.EntityId, out value))
		{
			value = new Dictionary<string, Microsoft.Office.Server.ActivityFeed.DeDupeList>(StringComparer.OrdinalIgnoreCase);
			m_eventsPerOwnerPerType.Add(ae.EntityId, value);
		}
		Microsoft.Office.Server.ActivityFeed.DeDupeList value2 = null;
		if (!value.TryGetValue(typeName, out value2))
		{
			value2 = new Microsoft.Office.Server.ActivityFeed.DeDupeList();
			value.Add(typeName, value2);
		}
		value2.Add(ae, changeKey, addKey, removeKey);
	}

	internal void Remove(long entityId, string typeName, string changeKey, string addKey, string removeKey)
	{
		Dictionary<string, Microsoft.Office.Server.ActivityFeed.DeDupeList> value = null;
		if (m_eventsPerOwnerPerType.TryGetValue(entityId, out value))
		{
			Microsoft.Office.Server.ActivityFeed.DeDupeList value2 = null;
			if (value.TryGetValue(typeName, out value2))
			{
				value2.Remove(changeKey, addKey, removeKey);
			}
		}
	}

	internal ActivityEvent Get(long entityId, string typeName, string changeKey, string addKey, string removeKey)
	{
		Dictionary<string, Microsoft.Office.Server.ActivityFeed.DeDupeList> value = null;
		if (!m_eventsPerOwnerPerType.TryGetValue(entityId, out value))
		{
			return null;
		}
		Microsoft.Office.Server.ActivityFeed.DeDupeList value2 = null;
		if (!value.TryGetValue(typeName, out value2))
		{
			return null;
		}
		return value2.Get(changeKey, addKey, removeKey);
	}
}
