using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPGCHelper
{
	private static SPGCHelper m_Local = new SPGCHelper();

	private int m_GCCollectionCount = -1;

	private bool m_HasEverRunGCInThrottlingPeriod;

	public static SPGCHelper Local => m_Local;

	private bool CompactLOH
	{
		get
		{
			bool result = true;
			try
			{
				result = !SPFarm.CheckFlag(ServerDebugFlags.DisableForceLOHCompaction);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(5006785u, ULSCat.msoulscat_WSS_Throttle, ULSTraceLevel.High, "Encountered exception when trying to access SPFarm LOH compaction setting: {0}", ex);
			}
			return result;
		}
	}

	private SPGCHelper()
	{
	}

	public void TriggerLOHCompactionForNextFullGC()
	{
		try
		{
			Type type = Type.GetType("System.Runtime.GCSettings", throwOnError: false, ignoreCase: false);
			if (type != null)
			{
				PropertyInfo property = type.GetProperty("LargeObjectHeapCompactionMode", BindingFlags.Static | BindingFlags.Public);
				if (property != null)
				{
					MethodInfo setMethod = property.GetSetMethod();
					if (setMethod != null)
					{
						setMethod.Invoke(null, new object[1] { 2 });
						ULS.SendTraceTag(5006786u, ULSCat.msoulscat_WSS_Throttle, ULSTraceLevel.Medium, "LargeObjectHeapCompactionMode set.  Next full GC will attempt to compact LOH heap.");
					}
					else
					{
						ULS.SendTraceTag(5006787u, ULSCat.msoulscat_WSS_Throttle, ULSTraceLevel.Verbose, "SPGCHelper could not find LargeObjectHeapCompactionMode setter.");
					}
				}
				else
				{
					ULS.SendTraceTag(5006788u, ULSCat.msoulscat_WSS_Throttle, ULSTraceLevel.Verbose, "SPGCHelper could not find LargeObjectHeapCompactionMode.");
				}
			}
			else
			{
				ULS.SendTraceTag(5006789u, ULSCat.msoulscat_WSS_Throttle, ULSTraceLevel.Verbose, "SPGCHelper could not find GCSettings.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5006790u, ULSCat.msoulscat_WSS_Throttle, ULSTraceLevel.Monitorable, "Encountered exception when trying to access GC LOH compaction setting: {0}", ex);
		}
	}

	internal bool TryToRunGCCollection()
	{
		bool flag = false;
		long processWorkingSet = GetProcessWorkingSet();
		if (processWorkingSet > 0)
		{
			ULS.SendTraceTag(1714777970u, ULSCat.msoulscat_WSS_Throttle, ULSTraceLevel.Medium, "Working Set before run GC {0} MB", (double)processWorkingSet / 1048576.0);
		}
		if (CompactLOH)
		{
			TriggerLOHCompactionForNextFullGC();
		}
		GC.Collect(GC.MaxGeneration, GCCollectionMode.Forced);
		GC.WaitForPendingFinalizers();
		flag = true;
		long processWorkingSet2 = GetProcessWorkingSet();
		if (processWorkingSet2 > 0)
		{
			ULS.SendTraceTag(1714777971u, ULSCat.msoulscat_WSS_Throttle, ULSTraceLevel.Medium, "Working Set after run GC {0} MB", (double)processWorkingSet2 / 1048576.0);
		}
		return flag;
	}

	public void CheckAndRunGCIfRequired(SPPerformanceInspector inspector)
	{
		if (inspector == null)
		{
			throw new ArgumentNullException("inspector");
		}
		if (inspector.IsInThrottling() && IsUnderMemoryPressure(inspector) && !m_HasEverRunGCInThrottlingPeriod)
		{
			if (GC.CollectionCount(GC.MaxGeneration) > m_GCCollectionCount)
			{
				ULS.SendTraceTag(1701339449u, ULSCat.msoulscat_WSS_Throttle, ULSTraceLevel.Medium, "Skip a Full GC since it has been run already");
			}
			else
			{
				TryToRunGCCollection();
				m_HasEverRunGCInThrottlingPeriod = true;
			}
		}
		else if (!inspector.IsInThrottling())
		{
			m_HasEverRunGCInThrottlingPeriod = false;
		}
		if (m_GCCollectionCount < GC.CollectionCount(GC.MaxGeneration) && CompactLOH)
		{
			TriggerLOHCompactionForNextFullGC();
		}
		m_GCCollectionCount = GC.CollectionCount(GC.MaxGeneration);
	}

	private bool IsUnderMemoryPressure(SPPerformanceInspector inspector)
	{
		bool result = false;
		foreach (SPSystemPerformanceMonitor excessiveMonitor in inspector.ExcessiveMonitors)
		{
			if (excessiveMonitor is SPSystemPerformanceCounterMonitor sPSystemPerformanceCounterMonitor && sPSystemPerformanceCounterMonitor.Category.Equals("Memory", StringComparison.OrdinalIgnoreCase) && sPSystemPerformanceCounterMonitor.Counter.Equals("Available Mbytes", StringComparison.OrdinalIgnoreCase))
			{
				result = true;
			}
		}
		return result;
	}

	private static long GetProcessWorkingSet()
	{
		long result = 0L;
		try
		{
			result = Environment.WorkingSet;
		}
		catch
		{
			ULS.SendTraceTag(1714777972u, ULSCat.msoulscat_WSS_Throttle, ULSTraceLevel.Medium, "Fail to get Working Set");
		}
		return result;
	}
}
