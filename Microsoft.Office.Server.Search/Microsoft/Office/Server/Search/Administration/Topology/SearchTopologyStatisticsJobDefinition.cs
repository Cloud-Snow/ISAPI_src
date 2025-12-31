using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.ServiceModel;
using Microsoft.Ceres.CoreServices.Admin;
using Microsoft.Ceres.CoreServices.Services.Remoting;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal sealed class SearchTopologyStatisticsJobDefinition : Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase
{
	private Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager;

	private Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager Manager
	{
		get
		{
			if (manager == null)
			{
				manager = base.SearchApplication.SearchTopologyManager;
			}
			return manager;
		}
	}

	public SearchTopologyStatisticsJobDefinition()
	{
	}

	public SearchTopologyStatisticsJobDefinition(SearchServiceApplication application)
		: base(GetJobName(application), GetJobTitle(application), application, null)
	{
		manager = application.SearchTopologyManager;
	}

	public static Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStatisticsJobDefinition GetJob(SearchServiceApplication application)
	{
		return Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetJob<Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStatisticsJobDefinition>(GetJobName(application));
	}

	private static string GetJobName(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, "SearchTopologyStatisticsJob-{0}", new object[1] { application.Id.ToString() });
	}

	private static string GetJobTitle(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, "Search Topology Statistics - {0}", new object[1] { application.DisplayName });
	}

	private IEnumerable<string> GetLocalNodeNames()
	{
		int num = 1;
		while (true)
		{
			try
			{
				IAdminServiceManagementAgent managementAgentClient = Manager.SystemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(Manager.SystemManager.NodeName, "AdminService");
				IEnumerable<NodeInfo> source = managementAgentClient.AllNodesInfo();
				string serverName = SPServer.Local.Name.ToUpper();
				return from x in source
					where x.Host.ToUpper() == serverName
					select x.Name;
			}
			catch (FaultException ex)
			{
				if (ex.Message.Contains("Admin service not on primary admin node") && num <= 3)
				{
					ULS.SendTraceTag(8255519u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Connected to AdminService which is not on the primary admin node. Reconnecting. Number of tries: {0}.", num);
					num++;
					Manager.Reconnect();
					continue;
				}
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(6673374u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Failed to obtain local node names. Number of tries: {0}. Exception: {1}", num, ex2);
				return Enumerable.Empty<string>();
			}
		}
	}

	private void LogNodeStatistics(string nodeName)
	{
		IRemotingManagementAgent managementAgentClient = Manager.SystemManager.GetManagementAgentClient<IRemotingManagementAgent>(nodeName, "Remoting");
		RemotingStatisticsBundle remotingStatisticsBundle = managementAgentClient.BundleAndResetStatistics();
		SearchTopologyRemotingStatistics searchTopologyRemotingStatistics = new SearchTopologyRemotingStatistics(remotingStatisticsBundle.ResetTime, nodeName, remotingStatisticsBundle.TotalConnectionRetries, remotingStatisticsBundle.TotalConnectionTimeouts, remotingStatisticsBundle.TotalEndpointRetries, remotingStatisticsBundle.TotalStaleServiceReferenceExceptions);
		searchTopologyRemotingStatistics.WriteLog();
		foreach (InvocationInfo invocationStatistic in remotingStatisticsBundle.InvocationStatistics)
		{
			if (!invocationStatistic.Identifier.EndsWith("*"))
			{
				SearchTopologyInvocationStatistics searchTopologyInvocationStatistics = new SearchTopologyInvocationStatistics(remotingStatisticsBundle.ResetTime, nodeName, invocationStatistic.Identifier, (int)invocationStatistic.TotalExecutionCount, invocationStatistic.MinExecutionTime, invocationStatistic.MaxExecutionTime, invocationStatistic.AverageExecutionTime, invocationStatistic.AverageNetworkTime, invocationStatistic.MinTransmittedDataSize, invocationStatistic.MaxTransmittedDataSize, invocationStatistic.AverageTransmittedDataSize, invocationStatistic.TotalTransmittedDataSize, invocationStatistic.MinReceivedDataSize, invocationStatistic.MaxReceivedDataSize, invocationStatistic.AverageReceivedDataSize);
				searchTopologyInvocationStatistics.WriteLog();
			}
		}
	}

	protected override void ExecuteTimerJob()
	{
		try
		{
			foreach (string localNodeName in GetLocalNodeNames())
			{
				LogNodeStatistics(localNodeName);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6673375u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search Topology Statistics Job failed: {0}", ex);
		}
	}

	protected override void SetSchedule()
	{
		base.Schedule = new SPHourlySchedule();
	}

	public static void EnsureJob(SearchServiceApplication application)
	{
		Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.EnsureSearchTimerJob(application, GetJobName(application), () => new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStatisticsJobDefinition(application));
	}
}
