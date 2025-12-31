using System;
using System.Diagnostics;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

internal class SPPerformanceCounterAgent : IDisposable
{
	private static PCID[] MonitoredCounts = new PCID[18]
	{
		PCID.GlobalHeapSize_Count,
		PCID.NativeHeap_Count,
		PCID.ActiveHeap_Count,
		PCID.NativeHeapSize_Count,
		PCID.TemplateCache_Size,
		PCID.TemplateCache_MaxSize,
		PCID.TemplateCacheXMLHit_Count,
		PCID.TemplateCacheXMLMiss_Count,
		PCID.TemplateCacheTotalHit_Count,
		PCID.TemplateCacheTotalMiss_Count,
		PCID.TemplateCacheRecordsAdded_Count,
		PCID.TemplateCacheRecordsCurrent_Count,
		PCID.TemplateCacheRecordsEvicted_Count,
		PCID.TemplateCacheRecord_Age,
		PCID.TemplateCacheScheduledTrim_Count,
		PCID.TemplateCacheLowMemoryTrim_Count,
		PCID.TemplateCacheRapidGrowthTrim_Count,
		PCID.SPThread_Count
	};

	private static PCID[] IISWorkerProcessMonitoredCounts = new PCID[9]
	{
		PCID.IncomingRate_Count,
		PCID.RejectRate_Count,
		PCID.Response_Time,
		PCID.RespondedRate_Count,
		PCID.CurrentRequest_Count,
		PCID.ThrottledRequest_Count,
		PCID.RequestUsage_Count,
		PCID.UserEngagementUsage_Count,
		PCID.AuditingEventRecord_Count
	};

	private Thread m_PerfmonThread;

	private ULSPerfmonInstance m_PerfmonInstance;

	private bool m_HasWrittenPid;

	private static bool m_IsIISWorkerProcess;

	private string m_InstanceName;

	public static SPPerformanceCounterAgent Current
	{
		get
		{
			SPMemoryInspector.Initialize();
			SPLongRunningRequestMonitor.Initialize();
			return SPProcessContext.Current.Get<SPPerformanceCounterAgent>();
		}
	}

	public string PerfmonCounterInstanceName => m_InstanceName;

	public SPPerformanceCounterAgent()
	{
		try
		{
			SpawnMonitorThread();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680897138u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Fail to create performance counter collection with error {0}.", ex.Message);
		}
	}

	public void Dispose()
	{
		if (m_PerfmonInstance != null)
		{
			m_PerfmonInstance.Dispose();
		}
	}

	private bool IsIgnoredProcess(string processName)
	{
		if (!processName.StartsWith("noderunner", StringComparison.OrdinalIgnoreCase))
		{
			return processName.StartsWith("hostcontrollerservice", StringComparison.OrdinalIgnoreCase);
		}
		return true;
	}

	private void SpawnMonitorThread()
	{
		bool flag = AppDomain.CurrentDomain.IsDefaultAppDomain();
		string processName = SPSecurity.ProcessName;
		bool flag2 = SPSecurity.CurrentProcessIsWebServer();
		bool flag3 = SPSecurity.CurrentProcessIsTimerService();
		if (IsIgnoredProcess(processName))
		{
			ULS.SendTraceTag(6693151u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Not starting SPPerfCounterMonitor in process {0}. Callstack: {1}", processName, SPUtility.StackTraceString(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium));
			return;
		}
		if (flag3)
		{
			SPRegularCpuMonitor.FUpdateConfig();
		}
		if (flag2 && flag)
		{
			ULS.SendTraceTag(1680897139u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Try to start performance counter collection in default domain of w3wp. Skip it. Callstack: {0}", SPUtility.StackTraceString(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium));
			return;
		}
		if (!flag2 && !flag && flag3)
		{
			ULS.SendTraceTag(1680897140u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Try to start performance counter collection in another app domain of {0}. Skip it", processName);
			return;
		}
		m_PerfmonThread = new Thread(UpdateSharePointPerfmonCounters);
		m_PerfmonThread.Name = "SPPerformanceCounterAgent";
		m_PerfmonThread.IsBackground = true;
		m_PerfmonThread.Start();
	}

	private void RecordProcessBoot()
	{
		string processName = SPSecurity.ProcessName;
		string text = (processName.StartsWith("w3wp", StringComparison.OrdinalIgnoreCase) ? Environment.GetEnvironmentVariable("APP_POOL_ID") : "N/A");
		int id = Process.GetCurrentProcess().Id;
		string friendlyName = AppDomain.CurrentDomain.FriendlyName;
		int id2 = AppDomain.CurrentDomain.Id;
		string commandLine = Environment.CommandLine;
		ULS.WaitForInitialization(30000);
		ULS.SendTraceTag(5904011u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Process {0} app pool name {1} starting, Process ID {2}, App Domain Name and ID {3}, {4}; Cmdline {5}", processName, text, id, friendlyName, id2, commandLine);
		ULSEvent.eventProcessBoot.Send(processName, text, id, friendlyName, id2, commandLine);
	}

	private void UpdateSharePointPerfmonCounters()
	{
		RecordProcessBoot();
		using SPTaskUsageAggregatedMonitoredScope sPTaskUsageAggregatedMonitoredScope = new SPTaskUsageAggregatedMonitoredScope(null, "SharePoint PerfMon Counters Refresh Scope", TraceSeverity.VerboseEx);
		while (true)
		{
			sPTaskUsageAggregatedMonitoredScope.Start();
			try
			{
				try
				{
					using SPRequestAny sPRequestAny = SPFarm.RequestAny;
					int num = MonitoredCounts.Length;
					ulong[] array = new ulong[num];
					int num2 = 0;
					if (!sPRequestAny.Request.CollectNativePerformanceCounters(out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++], out array[num2++]))
					{
						break;
					}
					array[num2++] = (uint)SPCurrentOperationCounter.s_CurrentOperations;
					if (m_PerfmonInstance == null)
					{
						SetupPerfmonCounterInstances();
					}
					for (int i = 0; i < num; i++)
					{
						try
						{
							m_PerfmonInstance.PerfmonSet(MonitoredCounts[i], (long)array[i]);
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(1768514416u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Unable to update the value of a system performance counter.  The following exception was thrown: {0}", ex.ToString());
						}
					}
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1622746u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Unable to update the value of a system performance counter.  The following exception was thrown: {0}", ex2.ToString());
				}
				if (m_IsIISWorkerProcess)
				{
					UpdateIISWorkerProcessCounters();
				}
				UpdateEventReceiversCounters();
				UpdateDatabaseCounters();
				UpdateSPXmlDocCacheCounters();
				UpdateServerHealthScoreCounters();
				UpdateConfigPerfCounters();
				if (!m_HasWrittenPid)
				{
					try
					{
						m_PerfmonInstance.PerfmonSet(PCID.Process_ID, SPSecurity.ProcessId);
						m_HasWrittenPid = true;
					}
					catch (Exception ex3)
					{
						ULS.SendTraceTag(892744546u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Unable to update the value of a system performance counter.  The following exception was thrown: {0}", ex3.ToString());
					}
				}
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(1717974385u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Unable to update the value of a system performance counter.  The following exception was thrown: {0}", ex4.ToString());
			}
			sPTaskUsageAggregatedMonitoredScope.Stop();
			Thread.Sleep(1000);
		}
	}

	private void UpdateIISWorkerProcessCounters()
	{
		int num = IISWorkerProcessMonitoredCounts.Length;
		ulong[] array = new ulong[num];
		SPRequestsProfiler local = SPRequestsProfiler.Local;
		int num2 = 0;
		array[num2++] = (uint)local.IncomingRate;
		array[num2++] = (uint)local.RejectRate;
		array[num2++] = (uint)local.ResponseTime;
		array[num2++] = (uint)local.ResponsedRate;
		array[num2++] = (uint)local.NumOfConcurrentRequest;
		array[num2++] = (uint)local.NumOfThrottledRequest;
		array[num2++] = (uint)local.RequestUsageCount;
		array[num2++] = (uint)local.UserEngagementUsageCount;
		array[num2++] = (uint)local.AuditingEventRecordCount;
		num = IISWorkerProcessMonitoredCounts.Length;
		for (int i = 0; i < num; i++)
		{
			try
			{
				m_PerfmonInstance.PerfmonSet(IISWorkerProcessMonitoredCounts[i], (long)array[i]);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1701984054u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Unable to update the value of a system performance counter.  The following exception was thrown: {0}", ex.ToString());
			}
		}
		local.Reset();
	}

	private void UpdateEventReceiversCounters()
	{
		try
		{
			m_PerfmonInstance.PerfmonSet(PCID.RunningLocalEventReceivers_Count, SPEventManager.RunningLocalEventReceiversCount);
			m_PerfmonInstance.PerfmonSet(PCID.RunningRemoteEventReceivers_Count, SPEventManager.RunningRemoteEventReceiversCount);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1917018u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.Verbose, "Unable to update the event receivers counters.  The following exception was thrown: {0}", ex.ToString());
		}
	}

	private void UpdateDatabaseCounters()
	{
		int queryCounts = SPSqlQueryCounter.QueryCounts;
		int queryTotalExecutingTime = SPSqlQueryCounter.QueryTotalExecutingTime;
		int finishedQueries = SPSqlQueryCounter.FinishedQueries;
		int num = ((finishedQueries != 0) ? (queryTotalExecutingTime / finishedQueries) : 0);
		try
		{
			m_PerfmonInstance.PerfmonSet(PCID.Execute_Sql_Count, queryCounts);
			m_PerfmonInstance.PerfmonSet(PCID.Sql_Query_Time, num);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(892744548u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Unable to update the value of a system performance counter.  The following exception was thrown: {0}", ex.ToString());
		}
		SPSqlQueryCounter.Reset();
	}

	private void UpdateSPXmlDocCacheCounters()
	{
		SPXmlDocCache.GetCounters(out var countTotalLiveItems, out var bytesTotalLiveItems, out var countTotalAlwaysLiveItems, out var bytesTotalAlwaysLiveItems, out var countTotalExpiredItems, out var bytesTotalExpiredItems, out var countTotalCacheHit, out var countTotalCacheMiss, out var countTotalGCItems, out var bytesTotalGCItems, out var countTotalResurrected);
		try
		{
			m_PerfmonInstance.PerfmonSet(PCID.ObjectCacheLive_Count, countTotalLiveItems);
			m_PerfmonInstance.PerfmonSet(PCID.ObjectCacheLive_Size, bytesTotalLiveItems);
			m_PerfmonInstance.PerfmonSet(PCID.ObjectCacheAlwaysLive_Count, countTotalAlwaysLiveItems);
			m_PerfmonInstance.PerfmonSet(PCID.ObjectCacheAlwaysLive_Size, bytesTotalAlwaysLiveItems);
			m_PerfmonInstance.PerfmonSet(PCID.ObjectCacheExpire_Count, countTotalExpiredItems);
			m_PerfmonInstance.PerfmonSet(PCID.ObjectCacheExpired_Size, bytesTotalExpiredItems);
			m_PerfmonInstance.PerfmonSet(PCID.ObjectCacheHit_Count, countTotalCacheHit);
			m_PerfmonInstance.PerfmonSet(PCID.ObjectCacheMiss_Count, countTotalCacheMiss);
			m_PerfmonInstance.PerfmonSet(PCID.ObjectCacheGC_Count, countTotalGCItems);
			m_PerfmonInstance.PerfmonSet(PCID.ObjectCacheGC_Size, bytesTotalGCItems);
			m_PerfmonInstance.PerfmonSet(PCID.ObjectCacheResurrected_Count, countTotalResurrected);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1647600228u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Unable to update the Xml doc cache performance counters.  The following exception was thrown: {0}", ex.ToString());
		}
	}

	private void UpdateServerHealthScoreCounters()
	{
		try
		{
			if (SPRequestModule.PerformanceInspector != null)
			{
				m_PerfmonInstance.PerfmonSet(PCID.HealthScore, SPRequestModule.PerformanceInspector.HealthScore);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1896673u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Unable to update the Server Health Score performance counter.  The following exception was thrown: {0}", ex.ToString());
		}
	}

	private void UpdateConfigPerfCounters()
	{
		try
		{
			SPConfigurationDatabase.GetPerfCounters(out var configobjectMemoryReadCount, out var configobjectFileReadCount, out var configobjectDBReadCount, out var configcollectionMemoryReadCount, out var configcollectionFileReadCount, out var configcollectionDBReadCount, out var confignameMemoryReadCount, out var confignameFileReadCount, out var confignameDBReadCount, out var configobjectClearCount, out var configcollectionClearCount, out var configobjectMemoryUpdateCount, out var configobjectFileUpdateCount, out var configobjectDBUpdateCount, out var configcollectionMemoryUpdateCount, out var configcollectionFileUpdateCount, out var confignameMemoryUpdateCount, out var totalReadOperationCount, out var totalReadSLAOperationCount, out var totalWriteOperationCount, out var totalWriteSLAOperationCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigObjectFileCacheRead_Count, configobjectFileReadCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigObjectMemoryCacheRead_Count, configobjectMemoryReadCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigObjectDBRead_Count, configobjectDBReadCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigCollectionFileCacheRead_Count, configcollectionFileReadCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigCollectionMemoryCacheRead_Count, configcollectionMemoryReadCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigCollectionDBRead_Count, configcollectionDBReadCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigNameFileCacheRead_Count, confignameFileReadCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigNameMemoryCacheRead_Count, confignameMemoryReadCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigNameDBRead_Count, confignameDBReadCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigObjectCacheClear_Count, configobjectClearCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigCollectionCacheClear_Count, configcollectionClearCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigObjectFileUpdate_Count, configobjectFileUpdateCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigObjectMemoryUpdate_Count, configobjectMemoryUpdateCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigObjectDBUpdate_Count, configobjectDBUpdateCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigCollectionFileUpdate_Count, configcollectionFileUpdateCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigCollectionMemoryUpdate_Count, configcollectionMemoryUpdateCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigNameMemoryUpdate_Count, confignameMemoryUpdateCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigTotalReadOperation_Count, totalReadOperationCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigTotalSLAReadOperation_Count, totalReadSLAOperationCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigTotalWriteOperation_Count, totalWriteOperationCount);
			m_PerfmonInstance.PerfmonSet(PCID.ConfigTotalSLAWriteOperation_Count, totalWriteSLAOperationCount);
			ULS.SendTraceTag(7673028u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Verbose, "Updated Performance counters for config cache.{0},{1},{2},{3},{4},{5},{6},{7}", configobjectFileReadCount, configobjectMemoryReadCount, configobjectDBReadCount, configcollectionFileReadCount, configcollectionMemoryReadCount, configcollectionDBReadCount, confignameMemoryReadCount, confignameDBReadCount);
			ULS.SendTraceTag(7973003u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Verbose, "Updated Write Performance counters for config cache.{0},{1},{2},{3},{4},{5},{6},{7}", configobjectClearCount, configcollectionClearCount, configobjectFileUpdateCount, configobjectMemoryUpdateCount, configobjectDBUpdateCount, configcollectionFileUpdateCount, configcollectionMemoryUpdateCount, confignameMemoryUpdateCount);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7673029u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Verbose, "Unable to update the Config performance counter.  The following exception was thrown: {0}", ex.ToString());
		}
	}

	private void SetupPerfmonCounterInstances()
	{
		if (m_PerfmonInstance == null)
		{
			if (m_InstanceName == null)
			{
				m_InstanceName = GetInstanceName();
			}
			m_PerfmonInstance = ULSPerfmonInstanceManager.GetInstance(POID.WSSInstance_Obj, m_InstanceName);
		}
	}

	[SharePointPermission(SecurityAction.Assert, Impersonate = true)]
	[SharePointPermission(SecurityAction.Assert, ObjectModel = true)]
	internal static string GetInstanceName()
	{
		string instanceName = SPSecurity.ProcessName;
		if (SPSecurity.CurrentProcessIsWebServer())
		{
			SecurityContext.RunAsProcess(delegate
			{
				try
				{
					string text = SPUtility.GetApplicationPoolName();
					if (string.IsNullOrEmpty(text))
					{
						text = instanceName;
					}
					instanceName = string.Format(CultureInfo.InvariantCulture, "{0}({1})", new object[2]
					{
						text,
						ProcessAppDomainName(AppDomain.CurrentDomain.FriendlyName)
					});
					if (instanceName.Length > 1024)
					{
						instanceName = instanceName.Substring(0, 1024);
					}
					instanceName = instanceName.Replace("/", "_");
					m_IsIISWorkerProcess = true;
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1768514417u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Unable to acquire the iis web site name for a w3wp process.  The following exception was thrown: {0}", ex.ToString());
				}
			});
		}
		else if (!SPSecurity.CurrentProcessIsTimerService())
		{
			bool flag = AppDomain.CurrentDomain.IsDefaultAppDomain();
			if (Process.GetProcessesByName(instanceName).Length > 1 || !flag)
			{
				instanceName = string.Format(CultureInfo.InvariantCulture, "{0}({1:X}#{2:X})", new object[3]
				{
					instanceName,
					SPSecurity.ProcessId,
					AppDomain.CurrentDomain.Id
				});
			}
		}
		ULS.SendTraceTag(8180316u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "instanceName: {0}", instanceName);
		return instanceName;
	}

	private static string ProcessAppDomainName(string appDomainName)
	{
		string text = appDomainName;
		if (text.StartsWith("/LM/W3SVC", StringComparison.OrdinalIgnoreCase))
		{
			int num = text.LastIndexOf("-", StringComparison.OrdinalIgnoreCase);
			if (num > 0)
			{
				text = text.Substring(0, num);
				num = text.LastIndexOf("-", StringComparison.OrdinalIgnoreCase);
				if (num > 0)
				{
					text = text.Substring(0, num);
				}
			}
		}
		return text;
	}
}
