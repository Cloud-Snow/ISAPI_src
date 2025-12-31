using System;
using System.Collections.Generic;
using Microsoft.Ceres.Flighting;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Ceres.SearchCore.Admin.Config;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class FlightingTopologyConfiguration : ITopologyConfiguration
{
	public sealed class Flights
	{
		private bool? overrideGenerateIndexSystems;

		private bool? overrideGenerateGraphIndexSystems;

		public bool TenantPartitioningGenerateIndexSystems => overrideGenerateIndexSystems ?? VariantConfiguration.IsFeatureEnabled(ExpFeatureId.TenantPartitioningGenerateIndexSystems);

		public bool TenantPartitioningGenerateGraphIndexSystems => overrideGenerateGraphIndexSystems ?? VariantConfiguration.IsFeatureEnabled(ExpFeatureId.TenantPartitioningGenerateGraphIndexSystems);

		public void OverrideFlights(bool generateIndexSystems, bool generateGraphIndexSystems)
		{
			overrideGenerateIndexSystems = generateIndexSystems;
			overrideGenerateGraphIndexSystems = generateGraphIndexSystems;
		}
	}

	private readonly bool graphServerEnabled;

	private readonly int fastServerIndexSystemsPerNode;

	private readonly int graphServerIndexSystemsPerNode;

	private readonly Flights flights;

	public bool GraphServerEnabled => graphServerEnabled;

	public TimeSpan TenantPartitioningClientCacheTTL { get; private set; }

	public TimeSpan TenantPartitioningSynchronizeInterval { get; private set; }

	public long TenantPartitioningMinimumTenantSizeOnLargeSystems { get; private set; }

	public long TenantPartitioningMaximumMovesPerIndexSystem { get; private set; }

	public long TenantPartitioningMaximumPendingDeleteTenant { get; private set; }

	public TimeSpan TenantPartitioningDeleteTimeout { get; private set; }

	public TimeSpan TenantPartitioningTenantSizeSyncInterval { get; private set; }

	public int PercentageCrawledForMoveSuccess { get; private set; }

	public TimeSpan TenantPartitioningUpdateGroupSyncTimeout { get; private set; }

	private int? GetInt(string name, List<Microsoft.Office.Server.Search.Administration.SearchSetting> searchSettings)
	{
		try
		{
			return (int)Microsoft.Office.Server.Search.Administration.SearchSetting.GetSetting(new Microsoft.Office.Server.Search.Administration.SearchSetting.SearchSettingId(name, Microsoft.Office.Server.Search.Administration.SearchSetting.SearchSettingDatabaseType.Config), searchSettings);
		}
		catch (ArgumentException)
		{
			return null;
		}
	}

	private TimeSpan? GetMillis(string name, List<Microsoft.Office.Server.Search.Administration.SearchSetting> searchSettings)
	{
		int? num = GetInt(name, searchSettings);
		if (!num.HasValue)
		{
			return null;
		}
		return TimeSpan.FromMilliseconds(num.Value);
	}

	public FlightingTopologyConfiguration(bool graphServerEnabled, List<Microsoft.Office.Server.Search.Administration.SearchSetting> searchSettings)
		: this(graphServerEnabled, searchSettings, new Flights())
	{
	}

	public FlightingTopologyConfiguration(bool graphServerEnabled, List<Microsoft.Office.Server.Search.Administration.SearchSetting> searchSettings, Flights flights)
	{
		DefaultTopologyConfiguration defaultTopologyConfiguration = new DefaultTopologyConfiguration();
		this.flights = flights;
		TenantPartitioningClientCacheTTL = GetMillis(Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_TenantPartitioning_ClientCacheTTLMS, searchSettings) ?? defaultTopologyConfiguration.TenantPartitioningClientCacheTTL;
		TenantPartitioningDeleteTimeout = GetMillis(Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_TenantPartitioning_DeleteTimeoutMS, searchSettings) ?? defaultTopologyConfiguration.TenantPartitioningDeleteTimeout;
		TenantPartitioningSynchronizeInterval = GetMillis(Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_TenantPartitioning_SynchronizeIntervalMS, searchSettings) ?? defaultTopologyConfiguration.TenantPartitioningSynchronizeInterval;
		TenantPartitioningTenantSizeSyncInterval = GetMillis(Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_TenantPartitioning_TenantSizeSyncIntervalMS, searchSettings) ?? defaultTopologyConfiguration.TenantPartitioningTenantSizeSyncInterval;
		TenantPartitioningMaximumMovesPerIndexSystem = ((long?)GetInt(Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_TenantPartitioning_MaxMovesPerIndexSystem, searchSettings)) ?? defaultTopologyConfiguration.TenantPartitioningMaximumMovesPerIndexSystem;
		TenantPartitioningMaximumPendingDeleteTenant = ((long?)GetInt(Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_TenantPartitioning_MaxPendingDeleteTenant, searchSettings)) ?? defaultTopologyConfiguration.TenantPartitioningMaximumPendingDeleteTenant;
		TenantPartitioningMinimumTenantSizeOnLargeSystems = ((long?)GetInt(Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_TenantPartitioning_MinTenantSizeOnLargeSystems, searchSettings)) ?? defaultTopologyConfiguration.TenantPartitioningMinimumTenantSizeOnLargeSystems;
		PercentageCrawledForMoveSuccess = GetInt(Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_TenantPartitioning_PercentageCrawledForMoveSuccess, searchSettings) ?? defaultTopologyConfiguration.PercentageCrawledForMoveSuccess;
		TenantPartitioningUpdateGroupSyncTimeout = GetMillis(Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_TenantPartitioning_UpdateGroupSyncTimeoutMS, searchSettings) ?? defaultTopologyConfiguration.TenantPartitioningUpdateGroupSyncTimeout;
		this.graphServerEnabled = graphServerEnabled;
		fastServerIndexSystemsPerNode = GetInt(Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_TenantPartitioning_SmallFSIndexSystemsPerNode, searchSettings) ?? 0;
		if (fastServerIndexSystemsPerNode == 0 && flights.TenantPartitioningGenerateIndexSystems)
		{
			fastServerIndexSystemsPerNode = 1;
		}
		graphServerIndexSystemsPerNode = GetInt(Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_TenantPartitioning_SmallGSIndexSystemsPerNode, searchSettings) ?? 0;
		if (graphServerIndexSystemsPerNode == 0 && flights.TenantPartitioningGenerateGraphIndexSystems)
		{
			graphServerIndexSystemsPerNode = 1;
		}
	}

	public int GetSmallIndexSystemsPerPartition(IndexSystemIndexType type)
	{
		return type switch
		{
			IndexSystemIndexType.FastServer => fastServerIndexSystemsPerNode, 
			IndexSystemIndexType.GraphServer => graphServerIndexSystemsPerNode, 
			_ => 0, 
		};
	}
}
