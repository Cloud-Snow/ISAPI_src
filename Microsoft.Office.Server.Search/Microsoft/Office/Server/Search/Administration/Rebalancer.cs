using System;
using System.Collections.Generic;
using Microsoft.Ceres.Common.Utils.Collections;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class Rebalancer
{
	private SearchServiceApplication ssa;

	private Microsoft.Office.Server.Search.Administration.RebalancerConfiguration config;

	public Rebalancer(SearchServiceApplication ssa, Microsoft.Office.Server.Search.Administration.RebalancerConfiguration config)
	{
		if (ssa == null)
		{
			throw new ArgumentNullException("ssa");
		}
		this.ssa = ssa;
		if (config == null)
		{
			throw new ArgumentNullException("config");
		}
		this.config = config;
	}

	public bool CrawlStoresAreUnbalanced(List<CrawlDatabaseInfo> crawlDatabases)
	{
		double standardDeviation = GetStandardDeviation(crawlDatabases);
		if (standardDeviation > (double)config.StandardDeviationImbalanceThreshold)
		{
			return true;
		}
		return false;
	}

	public List<Microsoft.Office.Server.Search.Administration.PartitionMove> Rebalance(List<CrawlDatabaseInfo> crawlDatabases)
	{
		Microsoft.Office.Server.Search.Administration.VictimPartitionCursor victimPartitionCursor = new Microsoft.Office.Server.Search.Administration.VictimPartitionCursor(crawlDatabases);
		Microsoft.Office.Server.Search.Administration.DatabaseSizeComparer comp = new Microsoft.Office.Server.Search.Administration.DatabaseSizeComparer(Microsoft.Office.Server.Search.Administration.DatabaseSizeComparer.SortOrder.Ascending);
		PriorityQueue<CrawlDatabaseInfo> priorityQueue = new PriorityQueue<CrawlDatabaseInfo>(comp);
		foreach (CrawlDatabaseInfo crawlDatabase in crawlDatabases)
		{
			priorityQueue.Add(crawlDatabase);
		}
		List<Microsoft.Office.Server.Search.Administration.PartitionMove> list = new List<Microsoft.Office.Server.Search.Administration.PartitionMove>();
		while (CrawlStoresAreUnbalanced(crawlDatabases) && victimPartitionCursor.HasNext())
		{
			CrawlDatabasePartitionInfo crawlDatabasePartitionInfo = victimPartitionCursor.Peek();
			CrawlDatabaseInfo crawlDatabaseInfo = priorityQueue.Peek();
			if (!ShouldMove(crawlDatabasePartitionInfo, crawlDatabaseInfo, crawlDatabases))
			{
				victimPartitionCursor.Skip();
				continue;
			}
			Microsoft.Office.Server.Search.Administration.PartitionMove partitionMove = new Microsoft.Office.Server.Search.Administration.PartitionMove(ssa.Id, crawlDatabasePartitionInfo.ID, crawlDatabasePartitionInfo.DocumentCount, crawlDatabasePartitionInfo.Parent.ID, crawlDatabaseInfo.ID);
			Microsoft.Office.Server.Search.Administration.RebalancerConfiguration rebalancerConfiguration = Microsoft.Office.Server.Search.Administration.RebalancerConfiguration.ReadFromRegistry(ssa);
			int seconds = (int)((double)crawlDatabasePartitionInfo.DocumentCount / (double)rebalancerConfiguration.EstimatedDocumentMovesPerSecond);
			partitionMove.CurrentWorkItemStatus.TimeToCompletion = new TimeSpan(0, 0, seconds);
			list.Add(partitionMove);
			crawlDatabasePartitionInfo = victimPartitionCursor.Pop();
			crawlDatabaseInfo.AddPartition(crawlDatabasePartitionInfo);
			priorityQueue.Update();
		}
		return list;
	}

	public List<Microsoft.Office.Server.Search.Administration.PartitionMove> Delete(List<CrawlDatabaseInfo> crawlDatabases, List<Guid> deletedDatabaseIDs, bool rebalanceAfterDelete)
	{
		List<CrawlDatabaseInfo> list = new List<CrawlDatabaseInfo>();
		foreach (CrawlDatabaseInfo crawlDatabase in crawlDatabases)
		{
			foreach (Guid deletedDatabaseID in deletedDatabaseIDs)
			{
				if (crawlDatabase.ID == deletedDatabaseID)
				{
					list.Add(crawlDatabase);
				}
			}
		}
		foreach (CrawlDatabaseInfo item2 in list)
		{
			crawlDatabases.Remove(item2);
		}
		if (crawlDatabases.Count == 0)
		{
			ULS.SendTraceTag(1664907u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Rebalancer.Delete:  Tried to delete all crawl databases.  Returning an empty list of partition moves.");
			return new List<Microsoft.Office.Server.Search.Administration.PartitionMove>();
		}
		Microsoft.Office.Server.Search.Administration.VictimPartitionCursor victimPartitionCursor = new Microsoft.Office.Server.Search.Administration.VictimPartitionCursor(list);
		Microsoft.Office.Server.Search.Administration.DatabaseSizeComparer comp = new Microsoft.Office.Server.Search.Administration.DatabaseSizeComparer(Microsoft.Office.Server.Search.Administration.DatabaseSizeComparer.SortOrder.Ascending);
		PriorityQueue<CrawlDatabaseInfo> priorityQueue = new PriorityQueue<CrawlDatabaseInfo>(comp);
		foreach (CrawlDatabaseInfo crawlDatabase2 in crawlDatabases)
		{
			priorityQueue.Add(crawlDatabase2);
		}
		List<Microsoft.Office.Server.Search.Administration.PartitionMove> list2 = new List<Microsoft.Office.Server.Search.Administration.PartitionMove>();
		while (victimPartitionCursor.HasNext())
		{
			CrawlDatabasePartitionInfo crawlDatabasePartitionInfo = victimPartitionCursor.Peek();
			CrawlDatabaseInfo crawlDatabaseInfo = priorityQueue.Peek();
			Microsoft.Office.Server.Search.Administration.PartitionMove item = new Microsoft.Office.Server.Search.Administration.PartitionMove(ssa.Id, crawlDatabasePartitionInfo.ID, crawlDatabasePartitionInfo.DocumentCount, crawlDatabasePartitionInfo.Parent.ID, crawlDatabaseInfo.ID);
			list2.Add(item);
			crawlDatabasePartitionInfo = victimPartitionCursor.Pop();
			crawlDatabaseInfo.AddPartition(crawlDatabasePartitionInfo);
			priorityQueue.Update();
		}
		if (!rebalanceAfterDelete)
		{
			return list2;
		}
		List<Microsoft.Office.Server.Search.Administration.PartitionMove> second = Rebalance(crawlDatabases);
		return CollapseMoveLists(list2, second);
	}

	private bool ShouldMove(CrawlDatabasePartitionInfo partition, CrawlDatabaseInfo destination, List<CrawlDatabaseInfo> crawlDatabases)
	{
		if (partition.Parent.ID == destination.ID)
		{
			return false;
		}
		double standardDeviation = GetStandardDeviation(crawlDatabases);
		CrawlDatabaseInfo parent = partition.Parent;
		parent.RemovePartition(partition);
		destination.AddPartition(partition);
		double standardDeviation2 = GetStandardDeviation(crawlDatabases);
		destination.RemovePartition(partition);
		parent.AddPartition(partition);
		double num = standardDeviation - standardDeviation2;
		return num >= (double)config.MinimumDecreaseInStandardDeviation;
	}

	private double GetStandardDeviation(List<CrawlDatabaseInfo> crawlDatabases)
	{
		int num = 0;
		foreach (CrawlDatabaseInfo crawlDatabase in crawlDatabases)
		{
			num += crawlDatabase.DocumentCount;
		}
		double num2 = (double)num / (double)crawlDatabases.Count;
		double num3 = 0.0;
		foreach (CrawlDatabaseInfo crawlDatabase2 in crawlDatabases)
		{
			double x = (double)crawlDatabase2.DocumentCount - num2;
			num3 += Math.Pow(x, 2.0);
		}
		return Math.Sqrt(num3 / (double)crawlDatabases.Count);
	}

	private List<Microsoft.Office.Server.Search.Administration.PartitionMove> CollapseMoveLists(List<Microsoft.Office.Server.Search.Administration.PartitionMove> first, List<Microsoft.Office.Server.Search.Administration.PartitionMove> second)
	{
		List<Microsoft.Office.Server.Search.Administration.PartitionMove> list = new List<Microsoft.Office.Server.Search.Administration.PartitionMove>();
		foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item2 in first)
		{
			list.Add(item2);
		}
		foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item3 in second)
		{
			bool flag = false;
			foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item4 in list)
			{
				if (item4.PartitionID == item3.PartitionID)
				{
					Microsoft.Office.Server.Search.Administration.PartitionMove item = new Microsoft.Office.Server.Search.Administration.PartitionMove(item4.SSAID, item4.PartitionID, item4.DocumentCount, item4.SourceDatabaseID, item3.DestinationDatabaseID);
					list.Remove(item4);
					list.Add(item);
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				list.Add(item3);
			}
		}
		return list;
	}
}
