using System;
using System.Collections;
using System.Threading;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.Query;

internal class TimeZoneManager
{
	private static Hashtable _GlobalTimeZones;

	internal static SPTimeZone LookupTimeZone(int timeZoneID)
	{
		if (timeZoneID < 0)
		{
			return null;
		}
		try
		{
			if (_GlobalTimeZones == null)
			{
				Hashtable hashtable = new Hashtable();
				SPTimeZoneCollection globalTimeZones = SPRegionalSettings.GlobalTimeZones;
				if (globalTimeZones != null)
				{
					foreach (SPTimeZone item in globalTimeZones)
					{
						hashtable.Add(Convert.ToInt32(item.ID), item);
					}
				}
				Interlocked.Exchange(ref _GlobalTimeZones, hashtable);
			}
			return (SPTimeZone)_GlobalTimeZones[timeZoneID];
		}
		catch (Exception)
		{
			return null;
		}
	}
}
