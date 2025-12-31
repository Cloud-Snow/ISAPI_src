using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Linq;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.Utils.Topology;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class SearchIndexSystemDao : Microsoft.Office.Server.Search.Administration.Topology.BaseDao<SearchIndexSystemInfo>
{
	private class SearchIndexSystemDaoHelper : Microsoft.Office.Server.Search.Administration.Topology.DaoHelper<SearchIndexSystemInfo>
	{
		protected override void IterateFields(SearchIndexSystemInfo t, Action<string, object> func)
		{
			func("Id", t.Id);
			func("Type", t.Type);
			func("IndexSystemName", t.IndexSystemName);
			func("SizeCategory", t.MaxPartitions);
			func("State", t.State);
			func("Ordinal", t.Ordinal);
			func("Size", 0);
			func("QueryLoad", 0);
			func("Partitions", SerializePartitions(t));
			func("LastCrawlCheckTime", (int)(t.LastCrawlCheckTime - SearchIndexSystemInfo.UnixEpoch).TotalSeconds);
		}

		protected override void IterateFields(Action<string> func)
		{
			IterateFields(new SearchIndexSystemInfo("", 0), delegate(string s, object o)
			{
				func(s);
			});
		}
	}

	private const string TableName = "MSSIndexSystemData";

	private readonly SearchIndexSystemDaoHelper helper = new SearchIndexSystemDaoHelper();

	private static string SerializePartitions(SearchIndexSystemInfo info)
	{
		string text = string.Empty;
		foreach (SearchIndexPartitionInfo indexPartition in info.IndexPartitions)
		{
			object obj = text;
			text = string.Concat(obj, indexPartition.Ordinal, ":", string.Join(",", indexPartition.ComponentOrdinals), ";");
		}
		return text;
	}

	private static IEnumerable<SearchIndexPartitionInfo> ParsePartitions(string partitionList)
	{
		List<SearchIndexPartitionInfo> list = new List<SearchIndexPartitionInfo>();
		string[] array = partitionList.Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries);
		string[] array2 = array;
		foreach (string text in array2)
		{
			string[] array3 = text.Split(':');
			SearchIndexPartitionInfo searchIndexPartitionInfo = new SearchIndexPartitionInfo(int.Parse(array3[0], NumberStyles.None));
			if (array3.Any())
			{
				string[] array4 = array3[1].Split(',');
				foreach (string s in array4)
				{
					searchIndexPartitionInfo.ComponentOrdinals.Add(int.Parse(s, NumberStyles.None));
				}
			}
			list.Add(searchIndexPartitionInfo);
		}
		return list;
	}

	public SearchIndexSystemDao(Microsoft.Office.Server.Search.Administration.IDbSession session)
		: base(session)
	{
	}

	public bool TableExists()
	{
		return SqlSession.HasTable("MSSIndexSystemData");
	}

	public override SearchIndexSystemInfo Load(Guid guid)
	{
		return LoadFirst("SELECT * FROM MSSIndexSystemData WHERE Id = @Id", new Dictionary<string, object> { { "@Id", guid } });
	}

	public override List<SearchIndexSystemInfo> LoadAllForParent(Guid parentGuid)
	{
		throw new NotImplementedException();
	}

	public SearchIndexSystemInfo Load(string indexSystemName)
	{
		return LoadFirst("SELECT * FROM MSSIndexSystemData WHERE IndexSystemName = @IndexSystemName", new Dictionary<string, object> { { "@IndexSystemName", indexSystemName } });
	}

	public List<SearchIndexSystemInfo> LoadAll()
	{
		return LoadAll("SELECT * FROM MSSIndexSystemData", new Dictionary<string, object>());
	}

	public override void Store(SearchIndexSystemInfo t)
	{
		helper.Store(SqlSession, "MSSIndexSystemData", t);
	}

	public void Delete(SearchIndexSystemInfo indexSystem)
	{
		using SqlCommand sqlCommand = new SqlCommand("DELETE FROM MSSIndexSystemData WHERE Id = @IndexSystemId");
		sqlCommand.Parameters.AddWithValue("@IndexSystemId", indexSystem.Id);
		SqlSession.ExecuteNonQuery(sqlCommand);
	}

	public void Update(SearchIndexSystemInfo nw, SearchIndexSystemInfo old)
	{
		helper.UpdateData(SqlSession, "MSSIndexSystemData", nw, old);
	}

	protected override SearchIndexSystemInfo Load(IDataRecord record)
	{
		SearchIndexSystemInfo searchIndexSystemInfo = new SearchIndexSystemInfo((Guid)record["Id"], (string)record["IndexSystemName"], (int)record["Ordinal"], (IndexSystemIndexType)record["Type"]);
		searchIndexSystemInfo.State = (long)record["State"];
		searchIndexSystemInfo.LastCrawlCheckTime = SearchIndexSystemInfo.UnixEpoch.AddSeconds((int)record["LastCrawlCheckTime"]);
		searchIndexSystemInfo.MaxPartitions = (int)record["SizeCategory"];
		SearchIndexSystemInfo searchIndexSystemInfo2 = searchIndexSystemInfo;
		searchIndexSystemInfo2.IndexPartitions.AddRange(ParsePartitions((string)record["Partitions"]));
		return searchIndexSystemInfo2;
	}
}
