using System.Collections.Generic;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Ceres.SearchCore.Utils.Topology;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal sealed class TenantDatabaseRepository : ITenantDatabaseRepository
{
	private readonly Dictionary<IndexSystemIndexType, ISearchTenantDatabase> databases = new Dictionary<IndexSystemIndexType, ISearchTenantDatabase>();

	public ISearchTenantDatabase this[IndexSystemIndexType type] => databases[type];

	public TenantDatabaseRepository(Microsoft.Office.Server.Search.Administration.IDbSession session, IIndexSystemRepository indexSystems, ITopologyConfiguration config)
	{
		databases[IndexSystemIndexType.FastServer] = new Microsoft.Office.Server.Search.Administration.Topology.SearchTenantDatabase(session, IndexSystemIndexType.FastServer, indexSystems, config);
		databases[IndexSystemIndexType.GraphServer] = new Microsoft.Office.Server.Search.Administration.Topology.SearchTenantDatabase(session, IndexSystemIndexType.GraphServer, indexSystems, config);
	}
}
