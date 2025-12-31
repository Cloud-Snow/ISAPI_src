using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Ceres.SearchCore.Utils.Topology;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class SearchTenantMappingDao : Microsoft.Office.Server.Search.Administration.Topology.BaseDao<SearchTenantInfo>
{
	private class SearchTenantMappingDaoHelper : Microsoft.Office.Server.Search.Administration.Topology.DaoHelper<SearchTenantInfo>
	{
		private readonly IndexSystemIndexType indexSystemType;

		public SearchTenantMappingDaoHelper(IndexSystemIndexType type)
		{
			indexSystemType = type;
		}

		private long ToBitMap(IEnumerable<IndexedUpdateGroup> updateGroups)
		{
			int num = 0;
			foreach (IndexedUpdateGroup updateGroup in updateGroups)
			{
				num |= 1 << updateGroup.Bit;
			}
			return num;
		}

		protected override void IterateFields(SearchTenantInfo t, Action<string, object> func)
		{
			func("TenantId", t.TenantId);
			func("IndexSystemType", indexSystemType);
			func("IndexSystem", (t.IndexSystem != null) ? t.IndexSystem.Ordinal : (-1));
			func("ScratchIndexSystem", (t.ScratchIndexSystem != null) ? t.ScratchIndexSystem.Ordinal : (-1));
			func("IdealStateOverride", (t.IdealStateOverride != null) ? t.IdealStateOverride.Ordinal : (-1));
			func("State", t.State);
			func("TimeStamp", (int)(t.TimeStamp - UnixEpoch).TotalSeconds);
			func("CrawlStartedTimestamp", (int)(t.CrawlStartedTimestamp - UnixEpoch).TotalSeconds);
			func("Size", t.Size);
			func("ScratchSize", t.ScratchSize);
			func("QueryStatistics", t.QueryStatistics);
			func("MovePriority", t.MovePriority);
			func("PendingUpdateGroups", ToBitMap(t.PendingUpdateGroups));
		}

		protected override void IterateFields(Action<string> func)
		{
			IterateFields(new SearchTenantInfo(Guid.Empty), delegate(string s, object o)
			{
				func(s);
			});
		}
	}

	private const string TableName = "MSSTenantMappingData";

	private static readonly DateTime UnixEpoch = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc);

	private readonly IndexSystemIndexType indexSystemType;

	private readonly SearchTenantMappingDaoHelper helper;

	private readonly IIndexSystemRepository indexSystems;

	public SearchTenantMappingDao(Microsoft.Office.Server.Search.Administration.IDbSession session, IndexSystemIndexType indexSystemType, IIndexSystemRepository indexSystems)
		: base(session)
	{
		this.indexSystemType = indexSystemType;
		helper = new SearchTenantMappingDaoHelper(indexSystemType);
		this.indexSystems = indexSystems;
	}

	public bool TableExists()
	{
		return SqlSession.HasTable("MSSTenantMappingData");
	}

	public override SearchTenantInfo Load(Guid guid)
	{
		return LoadFirst("SELECT * FROM MSSTenantMappingData WHERE TenantId=@TenantId AND IndexSystemType=@IndexSystemType", new Dictionary<string, object>
		{
			{ "@TenantId", guid },
			{ "@IndexSystemType", indexSystemType }
		});
	}

	public override List<SearchTenantInfo> LoadAllForParent(Guid parentGuid)
	{
		return LoadAll("SELECT * FROM MSSTenantMappingData ORDER BY IndexSystemName WHERE IndexSystemType=" + (int)indexSystemType);
	}

	public override void Store(SearchTenantInfo t)
	{
		helper.Store(SqlSession, "MSSTenantMappingData", t);
	}

	private SearchIndexSystemInfo GetSystem(object record)
	{
		int num = (int)record;
		if (num == -1)
		{
			return null;
		}
		return indexSystems.Get(num, indexSystemType);
	}

	private IEnumerable<IndexedUpdateGroup> GetUpdateGroups(int bitMap)
	{
		List<IndexedUpdateGroup> list = new List<IndexedUpdateGroup>();
		IndexedUpdateGroup[] allGroups = IndexedUpdateGroup.AllGroups;
		foreach (IndexedUpdateGroup indexedUpdateGroup in allGroups)
		{
			if ((bitMap & (1 << indexedUpdateGroup.Bit)) > 0)
			{
				list.Add(indexedUpdateGroup);
			}
		}
		return list;
	}

	protected override SearchTenantInfo Load(IDataRecord record)
	{
		SearchTenantInfo searchTenantInfo = new SearchTenantInfo((Guid)record["TenantId"], GetSystem(record["IndexSystem"]));
		searchTenantInfo.ScratchIndexSystem = GetSystem(record["ScratchIndexSystem"]);
		searchTenantInfo.IdealStateOverride = GetSystem(record["IdealStateOverride"]);
		searchTenantInfo.State = (TenantMappingState)record["State"];
		searchTenantInfo.TimeStamp = UnixEpoch.AddSeconds((int)record["Timestamp"]);
		searchTenantInfo.CrawlStartedTimestamp = UnixEpoch.AddSeconds((int)record["CrawlStartedTimestamp"]);
		searchTenantInfo.Size = (int)record["Size"];
		searchTenantInfo.ScratchSize = (int)record["ScratchSize"];
		searchTenantInfo.MovePriority = (int)record["MovePriority"];
		searchTenantInfo.QueryStatistics = (int)record["QueryStatistics"];
		SearchTenantInfo searchTenantInfo2 = searchTenantInfo;
		searchTenantInfo2.PendingUpdateGroups.UnionWith(GetUpdateGroups((int)record["PendingUpdateGroups"]));
		return searchTenantInfo2;
	}

	public List<SearchTenantInfo> GetTenantsForIndexSystem(SearchIndexSystemInfo indexSystem)
	{
		return LoadAll("SELECT * FROM MSSTenantMappingData WHERE IndexSystem=@Ordinal AND IndexSystemType=@Type", new Dictionary<string, object>
		{
			{ "@Ordinal", indexSystem.Ordinal },
			{
				"@Type",
				(int)indexSystemType
			}
		});
	}

	public List<SearchTenantInfo> GetAll()
	{
		return LoadAll("SELECT * FROM MSSTenantMappingData WHERE IndexSystemType=@Type", new Dictionary<string, object> { 
		{
			"@Type",
			(int)indexSystemType
		} });
	}

	public void Update(SearchTenantInfo newTenantMappingInfo, SearchTenantInfo oldTenantMappingInfo)
	{
		helper.UpdateData(SqlSession, "MSSTenantMappingData", newTenantMappingInfo, oldTenantMappingInfo);
	}

	public void ClearAll()
	{
		using SqlCommand command = new SqlCommand("DELETE FROM MSSTenantMappingData");
		SqlSession.ExecuteNonQuery(command);
	}
}
