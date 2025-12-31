using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.Office.Server.ActivityFeed;

internal class DeDupeList
{
	private Hashtable htChanges;

	private Hashtable htAdds;

	private Hashtable htRemoves;

	private List<ActivityEvent> eventList;

	internal List<ActivityEvent> EventList => eventList;

	internal DeDupeList()
	{
		htChanges = new Hashtable(StringComparer.OrdinalIgnoreCase);
		htAdds = new Hashtable(StringComparer.OrdinalIgnoreCase);
		htRemoves = new Hashtable(StringComparer.OrdinalIgnoreCase);
		eventList = new List<ActivityEvent>();
	}

	internal void Add(ActivityEvent ae, string changeKey, string addKey, string removeKey)
	{
		if ((changeKey == null || !htChanges.Contains(changeKey)) && (addKey == null || !htAdds.Contains(addKey)) && (removeKey == null || !htRemoves.Contains(removeKey)))
		{
			if (!eventList.Contains(ae))
			{
				eventList.Add(ae);
			}
			if (changeKey != null)
			{
				htChanges.Add(changeKey, ae);
			}
			if (addKey != null)
			{
				htAdds.Add(addKey, ae);
			}
			if (removeKey != null)
			{
				htRemoves.Add(removeKey, ae);
			}
		}
	}

	internal void Remove(string changeKey, string addKey, string removeKey)
	{
		if (changeKey != null && htChanges.Contains(changeKey))
		{
			ActivityEvent item = (ActivityEvent)htChanges[changeKey];
			htChanges.Remove(changeKey);
			eventList.Remove(item);
		}
		if (addKey != null && htAdds.Contains(addKey))
		{
			ActivityEvent item2 = (ActivityEvent)htAdds[addKey];
			htAdds.Remove(addKey);
			eventList.Remove(item2);
		}
		if (removeKey != null && htRemoves.Contains(removeKey))
		{
			ActivityEvent item3 = (ActivityEvent)htRemoves[removeKey];
			htRemoves.Remove(removeKey);
			eventList.Remove(item3);
		}
	}

	internal ActivityEvent Get(string changeKey, string addKey, string removeKey)
	{
		if (changeKey != null)
		{
			if (htChanges.Contains(changeKey))
			{
				return (ActivityEvent)htChanges[changeKey];
			}
		}
		else if (addKey != null)
		{
			if (htAdds.Contains(addKey))
			{
				return (ActivityEvent)htAdds[addKey];
			}
		}
		else if (removeKey != null && htRemoves.Contains(removeKey))
		{
			return (ActivityEvent)htRemoves[removeKey];
		}
		return null;
	}
}
