using System.Collections.Generic;
using System.Linq;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Ceres.SearchCore.Utils.Topology;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Topology;

namespace Microsoft.Office.Server.Search.TenantMapping;

internal static class DatabaseHelper
{
	internal static ISearchTenantDatabase GetTenantDatabase(Microsoft.Office.Server.Search.Administration.ISearchServiceApplicationAccessor ssa, IndexSystemIndexType type, ITopologyConfiguration config = null)
	{
		config = config ?? Microsoft.Office.Server.Search.Administration.Topology.SearchTopology.GetSettings(ssa);
		return GetTenantRepository(ssa, config)[type];
	}

	internal static ITenantDatabaseRepository GetTenantRepository(Microsoft.Office.Server.Search.Administration.ISearchServiceApplicationAccessor ssa, ITopologyConfiguration config = null)
	{
		config = config ?? Microsoft.Office.Server.Search.Administration.Topology.SearchTopology.GetSettings(ssa);
		Microsoft.Office.Server.Search.Administration.FailoverSqlSession session = new Microsoft.Office.Server.Search.Administration.FailoverSqlSession(ssa.SearchTopologyManager.SqlSession.ConnectionString);
		return new Microsoft.Office.Server.Search.Administration.Topology.TenantDatabaseRepository(session, GetIndexSystems(ssa, config), config);
	}

	internal static ISet<int> GetPartitions(ISearchTopology topology)
	{
		HashSet<int> hashSet = new HashSet<int>();
		foreach (IIndexComponent item in topology.GetComponents().OfType<IIndexComponent>())
		{
			hashSet.Add((int)item.IndexPartitionOrdinal);
		}
		return hashSet;
	}

	internal static IIndexSystemRepository GetIndexSystems(Microsoft.Office.Server.Search.Administration.ISearchServiceApplicationAccessor ssa, ITopologyConfiguration config = null)
	{
		config = config ?? Microsoft.Office.Server.Search.Administration.Topology.SearchTopology.GetSettings(ssa);
		IndexSystemGenerator indexSystemGenerator = new IndexSystemGenerator(ssa.ApplicationName, GetPartitions(ssa.ActiveTopology), config);
		Microsoft.Office.Server.Search.Administration.Topology.IndexSystemRepository parent = new Microsoft.Office.Server.Search.Administration.Topology.IndexSystemRepository(ssa.SearchTopologyManager.SqlSession, config, indexSystemGenerator);
		return new CachingIndexSystemRepository(parent, new SystemClock(), config.TenantPartitioningClientCacheTTL);
	}
}
