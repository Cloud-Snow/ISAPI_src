using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;

namespace Microsoft.Office.Server.FeedCache;

[DataContract(Name = "P", Namespace = "http://Microsoft/Office/Server/FeedCache")]
internal sealed class FeedCacheEntry : IExtensibleDataObject, IComparable
{
	internal class SortDescending : IComparer<Microsoft.Office.Server.FeedCache.FeedCacheEntry>
	{
		int IComparer<Microsoft.Office.Server.FeedCache.FeedCacheEntry>.Compare(Microsoft.Office.Server.FeedCache.FeedCacheEntry entryA, Microsoft.Office.Server.FeedCache.FeedCacheEntry entryB)
		{
			if (entryA == null)
			{
				return 1;
			}
			return entryB?.EntryModifiedUtcTime.CompareTo(entryA.EntryModifiedUtcTime) ?? (-1);
		}
	}

	private Microsoft.Office.Server.FeedCache.FeedCacheEntity m_cacheRegionEntity;

	private string m_entryIdentifier;

	private string m_cacheIdentifier;

	private Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList participantList;

	public ExtensionDataObject ExtensionData { get; set; }

	[DataMember(Name = "EID", EmitDefaultValue = false)]
	internal string EntryIdentifier
	{
		get
		{
			return m_entryIdentifier;
		}
		set
		{
			if (value.Contains('-'))
			{
				ULS.SendTraceTag(2171525u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "FeedCacheEntry.EntryIdentifier - Unexpected character found in identifier {0}", value);
				throw new InvalidOperationException();
			}
			m_entryIdentifier = value;
		}
	}

	[DataMember(Name = "M")]
	internal DateTime EntryModifiedUtcTime { get; set; }

	[DataMember(Name = "D1", EmitDefaultValue = false)]
	internal string EntryData { get; set; }

	[DataMember(Name = "MBT", EmitDefaultValue = false)]
	internal int MicroBlogType { get; set; }

	[DataMember(Name = "MBD", EmitDefaultValue = false)]
	internal int MicroBlogDefinitionId { get; set; }

	[DataMember(Name = "D2", EmitDefaultValue = false)]
	internal string EntrySecondaryData1 { get; set; }

	[DataMember(Name = "D3", EmitDefaultValue = false)]
	internal string EntrySecondaryData2 { get; set; }

	[DataMember(Name = "D4", EmitDefaultValue = false)]
	internal string EntrySecondaryData3 { get; set; }

	[DataMember(Name = "AD", EmitDefaultValue = false)]
	internal string AuthorDetails { get; set; }

	[DataMember(Name = "R1", EmitDefaultValue = false)]
	internal string RefEntityId { get; set; }

	[DataMember(Name = "R2", EmitDefaultValue = false)]
	internal string RefEntryId { get; set; }

	[DataMember(Name = "R3", EmitDefaultValue = false)]
	internal int RefEntityType { get; set; }

	[DataMember(Name = "PL", EmitDefaultValue = false)]
	internal string Participants { get; set; }

	[DataMember(Name = "ST", EmitDefaultValue = false)]
	internal int SecurityTrim { get; set; }

	[DataMember(Name = "DP", EmitDefaultValue = false)]
	internal string DigestParticipants { get; set; }

	[DataMember(Name = "En", EmitDefaultValue = false)]
	internal Microsoft.Office.Server.FeedCache.FeedCacheEntity CacheRegionEntity
	{
		get
		{
			return m_cacheRegionEntity;
		}
		private set
		{
			m_cacheRegionEntity = value;
		}
	}

	internal string CacheIdentifier
	{
		get
		{
			if (string.IsNullOrEmpty(m_cacheIdentifier))
			{
				m_cacheIdentifier = GetCacheIdentifier(CacheRegionEntity, m_entryIdentifier);
			}
			return m_cacheIdentifier;
		}
	}

	private Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList ParticipantList
	{
		get
		{
			if (participantList == null)
			{
				participantList = new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList();
			}
			return participantList;
		}
	}

	internal FeedCacheEntry(string entryIdentifier, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity = null)
	{
		EntryIdentifier = entryIdentifier;
		EntryModifiedUtcTime = DateTime.UtcNow;
		CacheRegionEntity = entity;
	}

	internal static string GetCacheIdentifier(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, string entryIdetifier)
	{
		if (entity != null && !entity.UseUniqueRegion)
		{
			return entryIdetifier + '-' + entity.CacheIdentifier;
		}
		return entryIdetifier;
	}

	internal static string GetEntryIdentifier(string cacheIdentifier)
	{
		string[] array = cacheIdentifier.Split('-');
		if (array.Length > 0)
		{
			return array[0];
		}
		return cacheIdentifier;
	}

	internal void InitProperties(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		CacheRegionEntity = entity;
		m_cacheIdentifier = null;
	}

	internal string PrepareForCache(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		CacheRegionEntity = entity;
		string cacheIdentifier = CacheIdentifier;
		CacheRegionEntity = null;
		return cacheIdentifier;
	}

	internal void AddParticipants(List<string> accountNames)
	{
		if (accountNames != null && accountNames.Count > 0)
		{
			ParticipantList.Add(accountNames);
			Participants = ParticipantList.ToString();
		}
	}

	internal void AddParticipants(Microsoft.Office.Server.Microfeed.SPFieldParticipantList accountNames)
	{
		if (accountNames != null && accountNames.Count > 0)
		{
			ParticipantList.Add(accountNames);
			Participants = ParticipantList.ToString();
		}
	}

	internal void AddParticipants(string accountName)
	{
		if (accountName != null)
		{
			ParticipantList.Add(accountName);
			Participants = ParticipantList.ToString();
		}
	}

	internal void MarkEntryAsInvalidForClient()
	{
		if (MicroBlogType != 0)
		{
			ULS.SendTraceTag(1923098u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheEntry.MarkEntryAsInvalidForClient() - marking entry {0} as invalid", EntryIdentifier);
			MicroBlogType = 0;
			string text = (AuthorDetails = null);
			string text3 = (EntrySecondaryData2 = text);
			string entryData = (EntrySecondaryData1 = text3);
			EntryData = entryData;
			string refEntityId = (RefEntryId = null);
			RefEntityId = refEntityId;
		}
	}

	internal void MarkEntryAsRefLookupPending()
	{
		if (!string.IsNullOrEmpty(RefEntryId))
		{
			RefEntityId = string.Empty;
		}
	}

	internal bool RefLookupPending()
	{
		if (!string.IsNullOrEmpty(RefEntryId))
		{
			return string.IsNullOrEmpty(RefEntityId);
		}
		return false;
	}

	internal bool EntryIsInvalidForClient()
	{
		if (MicroBlogType != 0)
		{
			return RefLookupPending();
		}
		return true;
	}

	internal bool EntryIsReference()
	{
		return (MicroBlogType & 0x1B8) != 0;
	}

	internal bool EntryIsPromotableReference()
	{
		return (MicroBlogType & 0x100) != 0;
	}

	int IComparable.CompareTo(object obj)
	{
		if (!(obj is Microsoft.Office.Server.FeedCache.FeedCacheEntry feedCacheEntry))
		{
			return 1;
		}
		return EntryModifiedUtcTime.CompareTo(feedCacheEntry.EntryModifiedUtcTime);
	}
}
