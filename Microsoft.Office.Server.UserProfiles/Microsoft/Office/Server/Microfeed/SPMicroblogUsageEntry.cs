using System;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[Serializable]
internal class SPMicroblogUsageEntry : SPUsageEntry, ISerializableUsageEntry
{
	private string m_topScopeName;

	private long m_totalDuration;

	private int m_SQLQuery_Count;

	private long m_SQLQuery_Duration;

	private long m_microblogService_Duration;

	private int m_microblogService_FollowedEntity_Count;

	private long m_microblogService_PopulateSocialGraph_Duration;

	private long m_microblogService_ProcessFeed_Duration;

	private long m_microblogService_ProcessReferencePosts_Duration;

	private int m_microblogService_ReferenceThread_Count;

	private int m_microblogService_ConsolidatedFeed_Count;

	private int m_microblogService_FeedParticipant_Count;

	private int m_feedCacheImpl_Count;

	private long m_feedCacheImpl_Duration;

	private int m_distributedCache_ReadWrite_Count;

	private long m_distributedCache_ReadWrite_Duration;

	private int m_distributedCache_Call_Count;

	private long m_distributedCache_Call_Duration;

	private int m_feedCacheImpl_Repopulation_Count;

	private long m_feedCacheImpl_Repopulation_Duration;

	private long m_feedCacheImpl_GetConsolidated_Duration;

	private long m_feedCacheImpl_GetPublished_Duration;

	private long m_feedCacheImpl_GetCategorical_Duration;

	private long m_feedCacheImpl_GetEntries_Duration;

	private int m_distributedCache_LMTQuery_Count;

	private long m_distributedCache_LMTQuery_Duration;

	private int m_distributedCache_GetObjectsByAnyTag_RegionCount;

	private long m_distributedCache_GetObjectsByAnyTag_Duration;

	private int m_distributedCache_GetObjectsByAnyTag_TotalTagCount;

	private int m_distributedCache_GetObjectsByAnyTag_MaxTagCount;

	private int m_feedCacheImpl_PostData_Count;

	private long m_feedCacheImpl_PostData_Size;

	private int m_feedCacheImpl_AddEntry_LMTMaxEntryCount;

	private long m_feedCacheImpl_EntityCleanup_Duration;

	private int m_feedCacheService_FollowedEntity_Count;

	private int m_feedCacheService_FeedCacheEntry_Count;

	private uint m_flags;

	internal string TopScopeName
	{
		get
		{
			return m_topScopeName;
		}
		set
		{
			m_topScopeName = value;
		}
	}

	internal long TotalDuration
	{
		get
		{
			return m_totalDuration;
		}
		set
		{
			m_totalDuration = value;
		}
	}

	internal int SQLQuery_Count
	{
		get
		{
			return m_SQLQuery_Count;
		}
		set
		{
			m_SQLQuery_Count = value;
		}
	}

	internal long SQLQuery_Duration
	{
		get
		{
			return m_SQLQuery_Duration;
		}
		set
		{
			m_SQLQuery_Duration = value;
		}
	}

	internal long MicroblogService_Duration
	{
		get
		{
			return m_microblogService_Duration;
		}
		set
		{
			m_microblogService_Duration = value;
		}
	}

	internal int MicroblogService_FollowedEntity_Count
	{
		get
		{
			return m_microblogService_FollowedEntity_Count;
		}
		set
		{
			m_microblogService_FollowedEntity_Count = value;
		}
	}

	internal long MicroblogService_PopulateSocialGraph_Duration
	{
		get
		{
			return m_microblogService_PopulateSocialGraph_Duration;
		}
		set
		{
			m_microblogService_PopulateSocialGraph_Duration = value;
		}
	}

	internal long MicroblogService_ProcessFeed_Duration
	{
		get
		{
			return m_microblogService_ProcessFeed_Duration;
		}
		set
		{
			m_microblogService_ProcessFeed_Duration = value;
		}
	}

	internal long MicroblogService_ProcessReferencePosts_Duration
	{
		get
		{
			return m_microblogService_ProcessReferencePosts_Duration;
		}
		set
		{
			m_microblogService_ProcessReferencePosts_Duration = value;
		}
	}

	internal int MicroblogService_ReferenceThread_Count
	{
		get
		{
			return m_microblogService_ReferenceThread_Count;
		}
		set
		{
			m_microblogService_ReferenceThread_Count = value;
		}
	}

	internal int MicroblogService_ConsolidatedFeed_Count
	{
		get
		{
			return m_microblogService_ConsolidatedFeed_Count;
		}
		set
		{
			m_microblogService_ConsolidatedFeed_Count = value;
		}
	}

	internal int MicroblogService_FeedParticipant_Count
	{
		get
		{
			return m_microblogService_FeedParticipant_Count;
		}
		set
		{
			m_microblogService_FeedParticipant_Count = value;
		}
	}

	internal int FeedCacheImpl_Count
	{
		get
		{
			return m_feedCacheImpl_Count;
		}
		set
		{
			m_feedCacheImpl_Count = value;
		}
	}

	internal long FeedCacheImpl_Duration
	{
		get
		{
			return m_feedCacheImpl_Duration;
		}
		set
		{
			m_feedCacheImpl_Duration = value;
		}
	}

	internal int DistributedCache_ReadWrite_Count
	{
		get
		{
			return m_distributedCache_ReadWrite_Count;
		}
		set
		{
			m_distributedCache_ReadWrite_Count = value;
		}
	}

	internal long DistributedCache_ReadWrite_Duration
	{
		get
		{
			return m_distributedCache_ReadWrite_Duration;
		}
		set
		{
			m_distributedCache_ReadWrite_Duration = value;
		}
	}

	internal int DistributedCache_Call_Count
	{
		get
		{
			return m_distributedCache_Call_Count;
		}
		set
		{
			m_distributedCache_Call_Count = value;
		}
	}

	internal long DistributedCache_Call_Duration
	{
		get
		{
			return m_distributedCache_Call_Duration;
		}
		set
		{
			m_distributedCache_Call_Duration = value;
		}
	}

	internal int FeedCacheImpl_Repopulation_Count
	{
		get
		{
			return m_feedCacheImpl_Repopulation_Count;
		}
		set
		{
			m_feedCacheImpl_Repopulation_Count = value;
		}
	}

	internal long FeedCacheImpl_Repopulation_Duration
	{
		get
		{
			return m_feedCacheImpl_Repopulation_Duration;
		}
		set
		{
			m_feedCacheImpl_Repopulation_Duration = value;
		}
	}

	internal long FeedCacheImpl_GetConsolidated_Duration
	{
		get
		{
			return m_feedCacheImpl_GetConsolidated_Duration;
		}
		set
		{
			m_feedCacheImpl_GetConsolidated_Duration = value;
		}
	}

	internal long FeedCacheImpl_GetPublished_Duration
	{
		get
		{
			return m_feedCacheImpl_GetPublished_Duration;
		}
		set
		{
			m_feedCacheImpl_GetPublished_Duration = value;
		}
	}

	internal long FeedCacheImpl_GetCategorical_Duration
	{
		get
		{
			return m_feedCacheImpl_GetCategorical_Duration;
		}
		set
		{
			m_feedCacheImpl_GetCategorical_Duration = value;
		}
	}

	internal long FeedCacheImpl_GetEntries_Duration
	{
		get
		{
			return m_feedCacheImpl_GetEntries_Duration;
		}
		set
		{
			m_feedCacheImpl_GetEntries_Duration = value;
		}
	}

	internal int DistributedCache_LMTQuery_Count
	{
		get
		{
			return m_distributedCache_LMTQuery_Count;
		}
		set
		{
			m_distributedCache_LMTQuery_Count = value;
		}
	}

	internal long DistributedCache_LMTQuery_Duration
	{
		get
		{
			return m_distributedCache_LMTQuery_Duration;
		}
		set
		{
			m_distributedCache_LMTQuery_Duration = value;
		}
	}

	internal int DistributedCache_GetObjectsByAnyTag_RegionCount
	{
		get
		{
			return m_distributedCache_GetObjectsByAnyTag_RegionCount;
		}
		set
		{
			m_distributedCache_GetObjectsByAnyTag_RegionCount = value;
		}
	}

	internal long DistributedCache_GetObjectsByAnyTag_Duration
	{
		get
		{
			return m_distributedCache_GetObjectsByAnyTag_Duration;
		}
		set
		{
			m_distributedCache_GetObjectsByAnyTag_Duration = value;
		}
	}

	internal int DistributedCache_GetObjectsByAnyTag_TotalTagCount
	{
		get
		{
			return m_distributedCache_GetObjectsByAnyTag_TotalTagCount;
		}
		set
		{
			m_distributedCache_GetObjectsByAnyTag_TotalTagCount = value;
		}
	}

	internal int DistributedCache_GetObjectsByAnyTag_MaxTagCount
	{
		get
		{
			return m_distributedCache_GetObjectsByAnyTag_MaxTagCount;
		}
		set
		{
			m_distributedCache_GetObjectsByAnyTag_MaxTagCount = value;
		}
	}

	internal int FeedCacheImpl_PostData_Count
	{
		get
		{
			return m_feedCacheImpl_PostData_Count;
		}
		set
		{
			m_feedCacheImpl_PostData_Count = value;
		}
	}

	internal long FeedCacheImpl_PostData_Size
	{
		get
		{
			return m_feedCacheImpl_PostData_Size;
		}
		set
		{
			m_feedCacheImpl_PostData_Size = value;
		}
	}

	internal int FeedCacheImpl_AddEntry_LMTMaxEntryCount
	{
		get
		{
			return m_feedCacheImpl_AddEntry_LMTMaxEntryCount;
		}
		set
		{
			m_feedCacheImpl_AddEntry_LMTMaxEntryCount = value;
		}
	}

	internal long FeedCacheImpl_EntityCleanup_Duration
	{
		get
		{
			return m_feedCacheImpl_EntityCleanup_Duration;
		}
		set
		{
			m_feedCacheImpl_EntityCleanup_Duration = value;
		}
	}

	internal int FeedCacheService_FollowedEntity_Count
	{
		get
		{
			return m_feedCacheService_FollowedEntity_Count;
		}
		set
		{
			m_feedCacheService_FollowedEntity_Count = value;
		}
	}

	internal int FeedCacheService_FeedCacheEntry_Count
	{
		get
		{
			return m_feedCacheService_FeedCacheEntry_Count;
		}
		set
		{
			m_feedCacheService_FeedCacheEntry_Count = value;
		}
	}

	internal uint Flags
	{
		get
		{
			return m_flags;
		}
		set
		{
			m_flags = value;
		}
	}

	internal bool FailedRequest
	{
		get
		{
			return GetFlag(Microsoft.Office.Server.Microfeed.BitField.failedRequest);
		}
		set
		{
			SetFlag(value, Microsoft.Office.Server.Microfeed.BitField.failedRequest);
		}
	}

	internal bool DistributedCacheFailure
	{
		get
		{
			return GetFlag(Microsoft.Office.Server.Microfeed.BitField.distributedCacheFailure);
		}
		set
		{
			SetFlag(value, Microsoft.Office.Server.Microfeed.BitField.distributedCacheFailure);
		}
	}

	internal bool CrossGeoCallMade
	{
		get
		{
			return GetFlag(Microsoft.Office.Server.Microfeed.BitField.crossGeoCallMade);
		}
		set
		{
			SetFlag(value, Microsoft.Office.Server.Microfeed.BitField.crossGeoCallMade);
		}
	}

	internal bool EntityRepopHappened
	{
		get
		{
			return GetFlag(Microsoft.Office.Server.Microfeed.BitField.entityRepopHappened);
		}
		set
		{
			SetFlag(value, Microsoft.Office.Server.Microfeed.BitField.entityRepopHappened);
		}
	}

	internal bool EntityRepopFailed
	{
		get
		{
			return GetFlag(Microsoft.Office.Server.Microfeed.BitField.entityRepopFailed);
		}
		set
		{
			SetFlag(value, Microsoft.Office.Server.Microfeed.BitField.entityRepopFailed);
		}
	}

	internal bool MissingLMTRegionFound
	{
		get
		{
			return GetFlag(Microsoft.Office.Server.Microfeed.BitField.missingLMTRegionFound);
		}
		set
		{
			SetFlag(value, Microsoft.Office.Server.Microfeed.BitField.missingLMTRegionFound);
		}
	}

	internal bool EntityCleanupHappened
	{
		get
		{
			return GetFlag(Microsoft.Office.Server.Microfeed.BitField.entityCleanupHappened);
		}
		set
		{
			SetFlag(value, Microsoft.Office.Server.Microfeed.BitField.entityCleanupHappened);
		}
	}

	public override Type ParentType => typeof(Microsoft.Office.Server.Microfeed.SPMicroblogUsageProvider);

	private bool GetFlag(Microsoft.Office.Server.Microfeed.BitField field)
	{
		return (m_flags & (uint)field) != 0;
	}

	private void SetFlag(bool value, Microsoft.Office.Server.Microfeed.BitField field)
	{
		if (value)
		{
			m_flags |= (uint)field;
		}
		else
		{
			m_flags &= (uint)(~field);
		}
	}

	internal void AddDurationFieldValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField field, long value)
	{
		checked
		{
			if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_Duration.Identifier)
			{
				MicroblogService_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_LMTQuery_Duration.Identifier)
			{
				DistributedCache_LMTQuery_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_Duration.Identifier)
			{
				DistributedCache_GetObjectsByAnyTag_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration.Identifier)
			{
				DistributedCache_Call_Count++;
				DistributedCache_Call_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration.Identifier)
			{
				FeedCacheImpl_Count++;
				FeedCacheImpl_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Repopulation_Duration.Identifier)
			{
				FeedCacheImpl_Repopulation_Count++;
				FeedCacheImpl_Repopulation_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetConsolidated_Duration.Identifier)
			{
				FeedCacheImpl_GetConsolidated_Duration += value;
				FeedCacheImpl_Count++;
				FeedCacheImpl_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetPublished_Duration.Identifier)
			{
				FeedCacheImpl_GetPublished_Duration += value;
				FeedCacheImpl_Count++;
				FeedCacheImpl_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetCategorical_Duration.Identifier)
			{
				FeedCacheImpl_GetCategorical_Duration += value;
				FeedCacheImpl_Count++;
				FeedCacheImpl_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetEntries_Duration.Identifier)
			{
				FeedCacheImpl_GetEntries_Duration += value;
				FeedCacheImpl_Count++;
				FeedCacheImpl_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_EntityCleanup_Duration.Identifier)
			{
				FeedCacheImpl_EntityCleanup_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_PopulateSocialGraph_Duration.Identifier)
			{
				MicroblogService_PopulateSocialGraph_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ProcessFeed_Duration.Identifier)
			{
				MicroblogService_ProcessFeed_Duration += value;
			}
			else if (field.Identifier == Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ProcessReferencePosts_Duration.Identifier)
			{
				MicroblogService_ProcessReferencePosts_Duration += value;
			}
		}
	}

	public SPMicroblogUsageEntry()
	{
	}

	internal SPMicroblogUsageEntry(SPKeyValuePairSerializationInfo info)
		: base(info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		info.TryGetValue<string>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.TopScopeName.Name, out m_topScopeName);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.TotalDuration.Name, out m_totalDuration);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.SQLQuery_Count.Name, out m_SQLQuery_Count);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.SQLQuery_Duration.Name, out m_SQLQuery_Duration);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_Duration.Name, out m_microblogService_Duration);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_FollowedEntity_Count.Name, out m_microblogService_FollowedEntity_Count);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_PopulateSocialGraph_Duration.Name, out m_microblogService_PopulateSocialGraph_Duration);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ProcessFeed_Duration.Name, out m_microblogService_ProcessFeed_Duration);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ProcessReferencePosts_Duration.Name, out m_microblogService_ProcessReferencePosts_Duration);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ReferenceThread_Count.Name, out m_microblogService_ReferenceThread_Count);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ConsolidatedFeed_Count.Name, out m_microblogService_ConsolidatedFeed_Count);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_FeedParticipant_Count.Name, out m_microblogService_FeedParticipant_Count);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Count.Name, out m_feedCacheImpl_Count);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration.Name, out m_feedCacheImpl_Duration);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_ReadWrite_Count.Name, out m_distributedCache_ReadWrite_Count);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_ReadWrite_Duration.Name, out m_distributedCache_ReadWrite_Duration);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Count.Name, out m_distributedCache_Call_Count);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration.Name, out m_distributedCache_Call_Duration);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Repopulation_Count.Name, out m_feedCacheImpl_Repopulation_Count);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Repopulation_Duration.Name, out m_feedCacheImpl_Repopulation_Duration);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetConsolidated_Duration.Name, out m_feedCacheImpl_GetConsolidated_Duration);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetPublished_Duration.Name, out m_feedCacheImpl_GetPublished_Duration);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetCategorical_Duration.Name, out m_feedCacheImpl_GetCategorical_Duration);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetEntries_Duration.Name, out m_feedCacheImpl_GetEntries_Duration);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_LMTQuery_Count.Name, out m_distributedCache_LMTQuery_Count);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_LMTQuery_Duration.Name, out m_distributedCache_LMTQuery_Duration);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_RegionCount.Name, out m_distributedCache_GetObjectsByAnyTag_RegionCount);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_Duration.Name, out m_distributedCache_GetObjectsByAnyTag_Duration);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_TotalTagCount.Name, out m_distributedCache_GetObjectsByAnyTag_TotalTagCount);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_MaxTagCount.Name, out m_distributedCache_GetObjectsByAnyTag_MaxTagCount);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_PostData_Count.Name, out m_feedCacheImpl_PostData_Count);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_PostData_Size.Name, out m_feedCacheImpl_PostData_Size);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_AddEntry_LMTMaxEntryCount.Name, out m_feedCacheImpl_AddEntry_LMTMaxEntryCount);
		info.TryGetValue<long>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_EntityCleanup_Duration.Name, out m_feedCacheImpl_EntityCleanup_Duration);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheService_FollowedEntity_Count.Name, out m_feedCacheService_FollowedEntity_Count);
		info.TryGetValue<int>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheService_FeedCacheEntry_Count.Name, out m_feedCacheService_FeedCacheEntry_Count);
		info.TryGetValue<uint>(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.Flags.Name, out m_flags);
	}

	public SPMicroblogUsageEntry(object[] value)
		: base(value)
	{
		checked
		{
			m_topScopeName = (string)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.TopScopeName.Identifier];
			m_totalDuration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.TotalDuration.Identifier];
			m_SQLQuery_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.SQLQuery_Count.Identifier];
			m_SQLQuery_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.SQLQuery_Duration.Identifier];
			m_microblogService_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_Duration.Identifier];
			m_microblogService_FollowedEntity_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_FollowedEntity_Count.Identifier];
			m_microblogService_PopulateSocialGraph_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_PopulateSocialGraph_Duration.Identifier];
			m_microblogService_ProcessFeed_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ProcessFeed_Duration.Identifier];
			m_microblogService_ProcessReferencePosts_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ProcessReferencePosts_Duration.Identifier];
			m_microblogService_ReferenceThread_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ReferenceThread_Count.Identifier];
			m_microblogService_ConsolidatedFeed_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ConsolidatedFeed_Count.Identifier];
			m_microblogService_FeedParticipant_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_FeedParticipant_Count.Identifier];
			m_feedCacheImpl_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Count.Identifier];
			m_feedCacheImpl_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration.Identifier];
			m_distributedCache_ReadWrite_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_ReadWrite_Count.Identifier];
			m_distributedCache_ReadWrite_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_ReadWrite_Duration.Identifier];
			m_distributedCache_Call_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Count.Identifier];
			m_distributedCache_Call_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration.Identifier];
			m_feedCacheImpl_Repopulation_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Repopulation_Count.Identifier];
			m_feedCacheImpl_Repopulation_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Repopulation_Duration.Identifier];
			m_feedCacheImpl_GetConsolidated_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetConsolidated_Duration.Identifier];
			m_feedCacheImpl_GetPublished_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetPublished_Duration.Identifier];
			m_feedCacheImpl_GetCategorical_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetCategorical_Duration.Identifier];
			m_feedCacheImpl_GetEntries_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetEntries_Duration.Identifier];
			m_distributedCache_LMTQuery_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_LMTQuery_Count.Identifier];
			m_distributedCache_LMTQuery_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_LMTQuery_Duration.Identifier];
			m_distributedCache_GetObjectsByAnyTag_RegionCount = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_RegionCount.Identifier];
			m_distributedCache_GetObjectsByAnyTag_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_Duration.Identifier];
			m_distributedCache_GetObjectsByAnyTag_TotalTagCount = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_TotalTagCount.Identifier];
			m_distributedCache_GetObjectsByAnyTag_MaxTagCount = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_MaxTagCount.Identifier];
			m_feedCacheImpl_PostData_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_PostData_Count.Identifier];
			m_feedCacheImpl_PostData_Size = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_PostData_Size.Identifier];
			m_feedCacheImpl_AddEntry_LMTMaxEntryCount = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_AddEntry_LMTMaxEntryCount.Identifier];
			m_feedCacheImpl_EntityCleanup_Duration = (long)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_EntityCleanup_Duration.Identifier];
			m_feedCacheService_FollowedEntity_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheService_FollowedEntity_Count.Identifier];
			m_feedCacheService_FeedCacheEntry_Count = (int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheService_FeedCacheEntry_Count.Identifier];
			m_flags = (uint)(int)value[SPUsageEntry.CommonColumnCount + Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.Flags.Identifier];
		}
	}

	void ISerializableUsageEntry.GetObjectData(SPKeyValuePairSerializationInfo info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.TopScopeName.Name, m_topScopeName);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.TotalDuration.Name, m_totalDuration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.SQLQuery_Count.Name, m_SQLQuery_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.SQLQuery_Duration.Name, m_SQLQuery_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_Duration.Name, m_microblogService_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_FollowedEntity_Count.Name, m_microblogService_FollowedEntity_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_PopulateSocialGraph_Duration.Name, m_microblogService_PopulateSocialGraph_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ProcessFeed_Duration.Name, m_microblogService_ProcessFeed_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ProcessReferencePosts_Duration.Name, m_microblogService_ProcessReferencePosts_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ReferenceThread_Count.Name, m_microblogService_ReferenceThread_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ConsolidatedFeed_Count.Name, m_microblogService_ConsolidatedFeed_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_FeedParticipant_Count.Name, m_microblogService_FeedParticipant_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Count.Name, m_feedCacheImpl_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration.Name, m_feedCacheImpl_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_ReadWrite_Count.Name, m_distributedCache_ReadWrite_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_ReadWrite_Duration.Name, m_distributedCache_ReadWrite_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Count.Name, m_distributedCache_Call_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration.Name, m_distributedCache_Call_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Repopulation_Count.Name, m_feedCacheImpl_Repopulation_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Repopulation_Duration.Name, m_feedCacheImpl_Repopulation_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetConsolidated_Duration.Name, m_feedCacheImpl_GetConsolidated_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetPublished_Duration.Name, m_feedCacheImpl_GetPublished_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetCategorical_Duration.Name, m_feedCacheImpl_GetCategorical_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetEntries_Duration.Name, m_feedCacheImpl_GetEntries_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_LMTQuery_Count.Name, m_distributedCache_LMTQuery_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_LMTQuery_Duration.Name, m_distributedCache_LMTQuery_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_RegionCount.Name, m_distributedCache_GetObjectsByAnyTag_RegionCount);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_Duration.Name, m_distributedCache_GetObjectsByAnyTag_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_TotalTagCount.Name, m_distributedCache_GetObjectsByAnyTag_TotalTagCount);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_MaxTagCount.Name, m_distributedCache_GetObjectsByAnyTag_MaxTagCount);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_PostData_Count.Name, m_feedCacheImpl_PostData_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_PostData_Size.Name, m_feedCacheImpl_PostData_Size);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_AddEntry_LMTMaxEntryCount.Name, m_feedCacheImpl_AddEntry_LMTMaxEntryCount);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_EntityCleanup_Duration.Name, m_feedCacheImpl_EntityCleanup_Duration);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheService_FollowedEntity_Count.Name, m_feedCacheService_FollowedEntity_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheService_FeedCacheEntry_Count.Name, m_feedCacheService_FeedCacheEntry_Count);
		info.AddValue(Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.Flags.Name, m_flags);
	}
}
