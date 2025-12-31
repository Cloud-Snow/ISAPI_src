using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration.Utilities;

internal class TimedMemoryCache<KeyT, ValueT> where KeyT : class
{
	private class CacheLock
	{
	}

	private readonly Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<KeyT, ValueT>[] entries;

	private readonly IDictionary<KeyT, int> dictionary;

	private readonly long cacheLifetime;

	private int clockHand;

	private readonly CacheLock mutex = new CacheLock();

	internal TimedMemoryCache(int cacheSize, long cacheLifetime)
	{
		entries = new Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<KeyT, ValueT>[cacheSize];
		dictionary = new Dictionary<KeyT, int>(cacheSize);
		this.cacheLifetime = cacheLifetime;
		clockHand = 0;
	}

	internal Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<KeyT, ValueT> Get(KeyT key, long now)
	{
		lock (mutex)
		{
			if (dictionary.TryGetValue(key, out var value))
			{
				Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<KeyT, ValueT> cacheEntry = entries[value];
				if (now - cacheEntry.Created < cacheLifetime)
				{
					cacheEntry.Used = true;
					return cacheEntry;
				}
				dictionary.Remove(key);
				cacheEntry.Used = false;
				cacheEntry.Value = default(ValueT);
				cacheEntry.Key = null;
			}
			return null;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<KeyT, ValueT> Update(KeyT key, ValueT value, long now)
	{
		lock (mutex)
		{
			Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<KeyT, ValueT> cacheEntry;
			if (dictionary.TryGetValue(key, out var value2))
			{
				cacheEntry = entries[value2];
			}
			else
			{
				cacheEntry = null;
				while (cacheEntry == null)
				{
					Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<KeyT, ValueT> cacheEntry2 = entries[clockHand];
					if (cacheEntry2 == null)
					{
						cacheEntry = new Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<KeyT, ValueT>();
						dictionary[key] = clockHand;
						cacheEntry.Key = key;
						entries[clockHand] = cacheEntry;
					}
					else if (cacheEntry2.Used && now - cacheEntry2.Created < cacheLifetime)
					{
						cacheEntry2.Used = false;
					}
					else
					{
						cacheEntry = cacheEntry2;
						if (cacheEntry2.Key != null)
						{
							dictionary.Remove(cacheEntry2.Key);
						}
						dictionary[key] = clockHand;
						cacheEntry.Key = key;
					}
					clockHand++;
					if (clockHand >= entries.Length)
					{
						clockHand = 0;
					}
				}
			}
			cacheEntry.Used = true;
			cacheEntry.Created = now;
			cacheEntry.Value = value;
			return cacheEntry;
		}
	}
}
