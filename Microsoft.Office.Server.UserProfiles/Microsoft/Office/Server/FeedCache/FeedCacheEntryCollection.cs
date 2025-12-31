using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.FeedCache;

[DataContract(Name = "PC", Namespace = "http://Microsoft/Office/Server/FeedCache")]
internal sealed class FeedCacheEntryCollection : IEnumerable<Microsoft.Office.Server.FeedCache.FeedCacheEntry>, IEnumerable
{
	[DataMember(Name = "En", EmitDefaultValue = false)]
	private List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> m_Entries;

	[DataMember(Name = "S", EmitDefaultValue = false)]
	private bool m_sorted;

	[DataMember(Name = "T", EmitDefaultValue = false)]
	internal bool ResultTimedOut { get; private set; }

	[DataMember(Name = "I", EmitDefaultValue = false)]
	internal bool ResultIncomplete { get; private set; }

	[DataMember(Name = "M", EmitDefaultValue = false)]
	internal int MaxItemsPerEntity { get; private set; }

	[DataMember(Name = "N", EmitDefaultValue = false)]
	internal DateTime? NewerThan { get; private set; }

	[DataMember(Name = "O", EmitDefaultValue = false)]
	internal DateTime? OlderThan { get; private set; }

	[DataMember(Name = "R", EmitDefaultValue = false)]
	internal bool ReturnDeleteMarker { get; private set; }

	[DataMember(Name = "D", EmitDefaultValue = false)]
	internal List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> LastDeleted { get; private set; }

	internal int Count => m_Entries.Count;

	internal Guid PartitionID
	{
		get
		{
			if (m_Entries.Count == 0)
			{
				throw new InvalidOperationException();
			}
			return m_Entries[0].CacheRegionEntity.PartitionID;
		}
	}

	internal FeedCacheEntryCollection()
		: this(null, null)
	{
	}

	internal FeedCacheEntryCollection(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Dictionary<string, object> entries)
		: this(entity, entries, int.MaxValue, null, null, ResultTimedOut: false)
	{
	}

	internal FeedCacheEntryCollection(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Dictionary<string, object> entries, int maxItemsPerEntity, DateTime? newerThan, DateTime? olderThan, bool ResultTimedOut)
	{
		m_Entries = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntry>();
		m_sorted = true;
		NewerThan = newerThan;
		OlderThan = olderThan;
		MaxItemsPerEntity = maxItemsPerEntity;
		this.ResultTimedOut = ResultTimedOut;
		if (entries != null && entity != null)
		{
			AddRange(entity, entries);
		}
	}

	private void AddToLastDeleted(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, DateTime lastDeleted)
	{
		if (LastDeleted == null)
		{
			LastDeleted = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair>();
		}
		Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair item = new Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair(entity, lastDeleted);
		if (!LastDeleted.Contains(item))
		{
			LastDeleted.Add(item);
		}
	}

	internal void Add(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entry == null)
		{
			throw new ArgumentNullException("entry");
		}
		AddInternal(entity, entry);
		m_sorted = false;
	}

	internal bool AddRange(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Dictionary<string, object> entriesKVP)
	{
		if (entriesKVP == null)
		{
			throw new ArgumentNullException("entriesKVP");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		StringBuilder stringBuilder = new StringBuilder();
		List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntry>();
		foreach (KeyValuePair<string, object> item in entriesKVP)
		{
			if (item.Value is Microsoft.Office.Server.FeedCache.FeedCacheEntry feedCacheEntry)
			{
				feedCacheEntry.EntryIdentifier = Microsoft.Office.Server.FeedCache.FeedCacheEntry.GetEntryIdentifier(item.Key);
				list.Add(feedCacheEntry);
				if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose))
				{
					stringBuilder.AppendFormat("Entry: {0}, Entity: {1} ; ", feedCacheEntry.EntryIdentifier, entity.CacheIdentifier);
				}
			}
		}
		ULS.SendTraceTag(2365321u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheEntryCollection.AddRange: Entries returned from cache: {0} Count: {1}", stringBuilder, list.Count);
		return AddRange(entity, list);
	}

	internal bool AddRange(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> entries, bool repop = false)
	{
		if (entries == null)
		{
			throw new ArgumentNullException("entries");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		checked
		{
			using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheEntryCollection.AddRange");
			long num = 0L;
			bool flag = !repop & Microsoft.Office.Server.FeedCache.FeedCacheRepopulation.DoesEntityRepopulationCallbackExist(entity.EntityType);
			bool flag2 = false;
			bool result = flag;
			entries.Sort(new Microsoft.Office.Server.FeedCache.FeedCacheEntry.SortDescending());
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry entry in entries)
			{
				if (entry == null)
				{
					continue;
				}
				if (!repop)
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FeedCacheImpl_PostData_Count++;
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FeedCacheImpl_PostData_Size += ((entry.EntryData != null) ? entry.EntryData.Length : 0) + ((entry.EntrySecondaryData1 != null) ? entry.EntrySecondaryData1.Length : 0) + ((entry.EntrySecondaryData2 != null) ? entry.EntrySecondaryData2.Length : 0) + ((entry.EntrySecondaryData3 != null) ? entry.EntrySecondaryData3.Length : 0);
				}
				if (flag && entry.EntryIdentifier.Equals("Rep", StringComparison.OrdinalIgnoreCase))
				{
					flag2 = true;
					if (entry.EntryModifiedUtcTime < DateTime.UtcNow)
					{
						ULS.SendTraceTag(2151323u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheEntryCollection.AddRange() found an expired repMarker. Will retry repopulation");
						result = true;
					}
					else
					{
						ULS.SendTraceTag(2126409u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheEntryCollection.AddRange() found a non-expired repMarker. Will not try repopulation");
						result = false;
					}
				}
				else if (entry.EntryIdentifier.Equals("Del", StringComparison.OrdinalIgnoreCase))
				{
					flag2 = true;
					if (ReturnDeleteMarker)
					{
						AddToLastDeleted(entity, entry.EntryModifiedUtcTime);
					}
				}
				else if (num <= MaxItemsPerEntity && AddInternal(entity, entry))
				{
					num++;
				}
			}
			if (m_Entries.Count > num)
			{
				m_sorted = false;
			}
			if (flag && !flag2 && num == 0)
			{
				result = true;
			}
			return result;
		}
	}

	private bool AddInternal(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry cacheEntry)
	{
		if (NewerThan.HasValue && cacheEntry.EntryModifiedUtcTime < NewerThan.Value)
		{
			return false;
		}
		if (OlderThan.HasValue && cacheEntry.EntryModifiedUtcTime >= OlderThan.Value)
		{
			return false;
		}
		if (m_Entries.Count > 0 && entity.PartitionID != PartitionID)
		{
			ULS.SendTraceTag(2214050u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "FeedCacheEntryCollection.AddInternal: Unexpected X-Tenant entry");
			throw new InvalidOperationException();
		}
		cacheEntry.InitProperties(entity);
		m_Entries.Add(cacheEntry);
		return true;
	}

	internal void AddRange(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection otherCollection)
	{
		m_Entries.AddRange(otherCollection.m_Entries);
		m_sorted = false;
		ResultTimedOut |= otherCollection.ResultTimedOut;
		ResultIncomplete |= otherCollection.ResultIncomplete;
	}

	internal void SetResultTimedOut()
	{
		ResultTimedOut = true;
		ResultIncomplete = true;
	}

	internal void SetResultIncomplete()
	{
		ResultIncomplete = true;
	}

	internal void SetReturnDeleteMarker()
	{
		ReturnDeleteMarker = true;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<Microsoft.Office.Server.FeedCache.FeedCacheEntry> GetEnumerator()
	{
		if (m_Entries == null)
		{
			throw new InvalidOperationException();
		}
		SortDescending();
		return m_Entries.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		if (m_Entries == null)
		{
			throw new InvalidOperationException();
		}
		SortDescending();
		return m_Entries.GetEnumerator();
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntry FindReferringEntry(string refEntryIdentifier)
	{
		return m_Entries.FirstOrDefault((Microsoft.Office.Server.FeedCache.FeedCacheEntry refEntry) => refEntry.RefEntryId == refEntryIdentifier);
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntry FindReferencedEntry(string entryIdentifer)
	{
		return m_Entries.FirstOrDefault((Microsoft.Office.Server.FeedCache.FeedCacheEntry refEntry) => refEntry.EntryIdentifier == entryIdentifer && !refEntry.EntryIsReference());
	}

	internal void MarkReferringEntryForDedupe(string refEntryIdentifier)
	{
		Microsoft.Office.Server.FeedCache.FeedCacheEntry feedCacheEntry = FindReferringEntry(refEntryIdentifier);
		if (feedCacheEntry != null)
		{
			feedCacheEntry.MarkEntryAsInvalidForClient();
			ULS.SendTraceTag(1923096u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheEntryCollection.MarkReferringEntryForDedupe() - de-dupe removal of entry {0} ref to entity {1} entry {2}", feedCacheEntry.EntryIdentifier, feedCacheEntry.RefEntityId, feedCacheEntry.RefEntryId);
		}
	}

	internal void MarkReferringEntryAsRefLookupPending(string refEntryIdentifier)
	{
		Microsoft.Office.Server.FeedCache.FeedCacheEntry feedCacheEntry = FindReferringEntry(refEntryIdentifier);
		if (feedCacheEntry != null)
		{
			feedCacheEntry.MarkEntryAsRefLookupPending();
			ULS.SendTraceTag(1923097u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheEntryCollection.MarkReferringEntryAsRefLookupPending() - entry {0} ref to entity {1} entry {2}", feedCacheEntry.EntryIdentifier, feedCacheEntry.RefEntityId, feedCacheEntry.RefEntryId);
		}
	}

	internal int RemoveInvalidatedEntries()
	{
		int count = m_Entries.Count;
		if (count > 0)
		{
			m_Entries.RemoveAll((Microsoft.Office.Server.FeedCache.FeedCacheEntry entry) => entry.EntryIsInvalidForClient());
		}
		return checked(count - m_Entries.Count);
	}

	internal List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> GetAllReferencePosts()
	{
		if (m_Entries.Count > 0)
		{
			return m_Entries.FindAll(delegate(Microsoft.Office.Server.FeedCache.FeedCacheEntry entry)
			{
				if (!string.IsNullOrWhiteSpace(entry.RefEntityId) && !string.IsNullOrWhiteSpace(entry.RefEntryId))
				{
					if (FindReferencedEntry(entry.RefEntryId) == null)
					{
						return true;
					}
					entry.MarkEntryAsInvalidForClient();
				}
				return false;
			});
		}
		return new List<Microsoft.Office.Server.FeedCache.FeedCacheEntry>();
	}

	private void SortDescending()
	{
		if (!m_sorted)
		{
			m_Entries.Sort(new Microsoft.Office.Server.FeedCache.FeedCacheEntry.SortDescending());
			m_sorted = true;
		}
	}
}
