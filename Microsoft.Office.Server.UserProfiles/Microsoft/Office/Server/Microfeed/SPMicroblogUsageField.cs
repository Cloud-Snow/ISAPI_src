using System;
using System.Collections.Generic;
using System.Data;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicroblogUsageField
{
	private readonly int m_identifier;

	private readonly string m_name;

	private readonly SqlDbType m_type;

	private static readonly List<Microsoft.Office.Server.Microfeed.SPMicroblogUsageField> s_idMap = new List<Microsoft.Office.Server.Microfeed.SPMicroblogUsageField>();

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField TopScopeName = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("TopScopeName", SqlDbType.NVarChar);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField TotalDuration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("TotalDuration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField SQLQuery_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("SQLQuery_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField SQLQuery_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("SQLQuery_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField MicroblogService_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("MicroblogService_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField DistributedCache_ReadWrite_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("DistributedCache_ReadWrite_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField DistributedCache_ReadWrite_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("DistributedCache_ReadWrite_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField DistributedCache_Call_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("DistributedCache_Call_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField DistributedCache_Call_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("DistributedCache_Call_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_Repopulation_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_Repopulation_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_Repopulation_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_Repopulation_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_GetConsolidated_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_GetConsolidated_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_GetPublished_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_GetPublished_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_GetCategorical_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_GetCategorical_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_GetEntries_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_GetEntries_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField DistributedCache_LMTQuery_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("DistributedCache_LMTQuery_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField DistributedCache_LMTQuery_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("DistributedCache_LMTQuery_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField DistributedCache_GetObjectsByAnyTag_RegionCount = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("DistributedCache_GetObjectsByAnyTag_RegionCount", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField DistributedCache_GetObjectsByAnyTag_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("DistributedCache_GetObjectsByAnyTag_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField DistributedCache_GetObjectsByAnyTag_TotalTagCount = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("DistributedCache_GetObjectsByAnyTag_TotalTagCount", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField DistributedCache_GetObjectsByAnyTag_MaxTagCount = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("DistributedCache_GetObjectsByAnyTag_MaxTagCount", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_PostData_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_PostData_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_PostData_Size = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_PostData_Size", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_AddEntry_LMTMaxEntryCount = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_AddEntry_LMTMaxEntryCount", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheImpl_EntityCleanup_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheImpl_EntityCleanup_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField MicroblogService_FollowedEntity_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("MicroblogService_FollowedEntity_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField MicroblogService_PopulateSocialGraph_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("MicroblogService_PopulateSocialGraph_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField MicroblogService_ProcessFeed_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("MicroblogService_ProcessFeed_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField MicroblogService_ProcessReferencePosts_Duration = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("MicroblogService_ProcessReferencePosts_Duration", SqlDbType.BigInt);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField MicroblogService_ReferenceThread_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("MicroblogService_ReferenceThread_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField MicroblogService_ConsolidatedFeed_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("MicroblogService_ConsolidatedFeed_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField MicroblogService_FeedParticipant_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("MicroblogService_FeedParticipant_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheService_FollowedEntity_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheService_FollowedEntity_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField FeedCacheService_FeedCacheEntry_Count = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("FeedCacheService_FeedCacheEntry_Count", SqlDbType.Int);

	internal static readonly Microsoft.Office.Server.Microfeed.SPMicroblogUsageField Flags = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageField("Flags", SqlDbType.Int);

	internal int Identifier => m_identifier;

	internal string Name => m_name;

	internal SqlDbType Type => m_type;

	internal static int TotalCount => s_idMap.Count;

	public override string ToString()
	{
		return Name;
	}

	public static explicit operator Microsoft.Office.Server.Microfeed.SPMicroblogUsageField(int identifier)
	{
		if (identifier >= s_idMap.Count || identifier < 0)
		{
			throw new InvalidCastException();
		}
		return s_idMap[identifier];
	}

	private SPMicroblogUsageField(string name, SqlDbType type)
	{
		m_identifier = s_idMap.Count;
		m_name = name;
		m_type = type;
		s_idMap.Add(this);
	}
}
