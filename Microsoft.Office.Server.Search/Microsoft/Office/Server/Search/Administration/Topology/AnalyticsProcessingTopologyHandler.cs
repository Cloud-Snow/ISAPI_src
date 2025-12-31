using System;
using System.Collections.Generic;
using System.Linq;
using System.ServiceModel;
using System.Threading;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class AnalyticsProcessingTopologyHandler : Microsoft.Office.Server.Search.Administration.Topology.CeresTopologyHandler
{
	private const int analysisEngineTimeout = 3600;

	public AnalyticsProcessingTopologyHandler(Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager)
		: base(manager, typeof(AnalyticsProcessingComponent))
	{
	}

	public override void RedistributeData(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology)
	{
		if (newTopology == null)
		{
			return;
		}
		IEnumerable<AnalyticsProcessingComponent> enumerable = new List<AnalyticsProcessingComponent>();
		if (previousTopology != null)
		{
			enumerable = previousTopology.Components.OfType<AnalyticsProcessingComponent>();
		}
		IEnumerable<AnalyticsProcessingComponent> enumerable2 = newTopology.Components.OfType<AnalyticsProcessingComponent>();
		List<string> list = new List<string>();
		foreach (AnalyticsProcessingComponent item in enumerable)
		{
			bool flag = false;
			foreach (AnalyticsProcessingComponent item2 in enumerable2)
			{
				if (item.EqualsDeployment(item2))
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				list.Add(item.Name);
				ULS.SendTraceTag(1369180u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Analytics Processing Component {0} no longer exists in the new topology", item.Name);
			}
		}
		int num = 0;
		foreach (AnalyticsProcessingComponent item3 in enumerable)
		{
			num += (int)item3.NumProcessingTasksInParallel;
		}
		int num2 = 0;
		foreach (AnalyticsProcessingComponent item4 in enumerable2)
		{
			num2 += (int)item4.NumProcessingTasksInParallel;
		}
		bool flag2 = num != num2;
		int num3 = enumerable.Count();
		int num4 = enumerable2.Count();
		bool flag3 = num3 != num4;
		if (list.Count > 0 || flag3 || flag2)
		{
			DoRedistributeData(list, num2, num4);
		}
	}

	private void DoRedistributeData(List<string> removedWorkers, int sumProcessingTasksInParallel, int numberOfWorkers)
	{
		int millisecondsTimeout = 10000;
		Microsoft.Office.Server.Search.Administration.Topology.StepwiseTimer stepwiseTimer = new Microsoft.Office.Server.Search.Administration.Topology.StepwiseTimer(new int[2] { 0, 60 }, 3600);
		ULS.SendTraceTag(2233872u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Starting redistribution of data for analysis engine");
		bool flag = false;
		while (true)
		{
			try
			{
				IAnalysisEngineAgent managementAgentClient = Manager.SystemManager.GetManagementAgentClient<IAnalysisEngineAgent>(Manager.SystemManager.NodeName, "AnalysisEngineComponent");
				((IContextChannel)managementAgentClient).OperationTimeout = TimeSpan.FromMinutes(10.0);
				managementAgentClient.RedistributeData(removedWorkers, sumProcessingTasksInParallel, numberOfWorkers);
				if (flag)
				{
					ULS.SendTraceTag(2233873u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Redistribution of data for analysis engine completed successfully after retrying");
				}
				else
				{
					ULS.SendTraceTag(2233874u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Redistribution of data for analysis engine completed successfully");
				}
				break;
			}
			catch (Exception ex)
			{
				if (stepwiseTimer.FinalTimeout())
				{
					ULS.SendTraceTag(1603553u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "Failed to redistribute data in Analysis Engine: {0}", ex);
					throw;
				}
				if (stepwiseTimer.Timeout())
				{
					ULS.SendTraceTag(1603554u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to redistribute data in Analysis Engine: {0}, will try again", ex.Message);
				}
				flag = true;
			}
			try
			{
				if (!Manager.Admin.Reconnect())
				{
					throw new InvalidOperationException("Manager.Admin.Reconnect() returned false");
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2233875u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Reconnect to admin node during redistribution of data failed, will try again: {0}", ex2);
			}
			Thread.Sleep(millisecondsTimeout);
		}
	}
}
