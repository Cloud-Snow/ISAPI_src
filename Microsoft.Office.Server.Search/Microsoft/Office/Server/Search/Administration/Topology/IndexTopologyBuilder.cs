using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.Admin.Model;
using Microsoft.Ceres.SearchCore.Utils.Topology;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal static class IndexTopologyBuilder
{
	private static IEnumerable<IIndexComponent> GetIndexComponentsForModel(SearchIndexSystemInfo info, IEnumerable<IIndexComponent> indexComponents)
	{
		List<int> partitions = new List<int>();
		foreach (List<int> item in info.IndexPartitions.Select((SearchIndexPartitionInfo x) => x.ComponentOrdinals))
		{
			partitions.AddRange(item);
		}
		return indexComponents.ToList().FindAll((IIndexComponent x) => partitions.Contains((int)x.IndexPartitionOrdinal));
	}

	private static Dictionary<int, List<IIndexComponent>> BuildColumns(SearchIndexSystemInfo info, IEnumerable<IIndexComponent> indexComponents)
	{
		List<SearchIndexPartitionInfo> list = info.IndexPartitions.ToList();
		list.Sort((SearchIndexPartitionInfo x, SearchIndexPartitionInfo y) => x.Ordinal.CompareTo(y.Ordinal));
		Dictionary<int, List<IIndexComponent>> dictionary = new Dictionary<int, List<IIndexComponent>>();
		foreach (SearchIndexPartitionInfo item in list)
		{
			List<IIndexComponent> list2 = new List<IIndexComponent>();
			dictionary[item.Ordinal] = list2;
			foreach (int componentOrdinal in item.ComponentOrdinals)
			{
				Func<IIndexComponent, bool> predicate = (IIndexComponent component) => component.IndexPartitionOrdinal == componentOrdinal;
				list2.AddRange(indexComponents.Where(predicate));
			}
		}
		return dictionary;
	}

	internal static IndexSystemTopology BuildRowColumnTopology(SearchIndexSystemInfo info, IEnumerable<IIndexComponent> indexComponents)
	{
		Dictionary<int, List<IIndexComponent>> dictionary = BuildColumns(info, indexComponents);
		int num = ((dictionary.Count > 0) ? dictionary.Values.Max((List<IIndexComponent> x) => x.Count) : 0);
		List<IIndexSystemRow> list = new List<IIndexSystemRow>();
		for (int num2 = 0; num2 < num; num2++)
		{
			int closureRow = num2;
			string[] columns = dictionary.Select((KeyValuePair<int, List<IIndexComponent>> column) => (column.Value.Count <= closureRow) ? null : column.Value[closureRow].Name).ToArray();
			IndexSystemRow indexSystemRow = new IndexSystemRow();
			indexSystemRow.Columns = columns;
			IndexSystemRow item = indexSystemRow;
			list.Add(item);
		}
		IndexSystemTopology indexSystemTopology = new IndexSystemTopology();
		indexSystemTopology.RowColumnTopology = new IndexSystemRowColumnTopology
		{
			Rows = list.ToArray()
		};
		return indexSystemTopology;
	}

	internal static IIndexNodeOptions[] GetNodeOptions(SearchIndexSystemInfo info, IEnumerable<IIndexComponent> indexComponents)
	{
		IEnumerable<IIndexComponent> indexComponentsForModel = GetIndexComponentsForModel(info, indexComponents);
		List<IndexNodeOptions> list = new List<IndexNodeOptions>();
		foreach (IIndexComponent item in indexComponentsForModel)
		{
			list.Add(new IndexNodeOptions
			{
				NodeName = item.Name,
				RootDirectory = item.RootDirectory,
				IndexPartitionOrdinal = (int)item.IndexPartitionOrdinal
			});
		}
		return list.ToArray();
	}
}
