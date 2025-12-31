using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Utilities;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPCPUCycleCounter : ISPRTScopedPerformanceMonitor, ISPScopedPerformanceMonitor, IDisposable, ISPPerformanceMonitor, ISupportNameValuePairsSerialization, IFlexibleMonitor
{
	private long m_MaxValue;

	private long m_TotalCycles;

	private SPCPUCycleData m_DefaultData;

	private static string s_Name;

	private SPMonitoredScope m_Scope;

	private static long s_cyclesPerMillisecond;

	internal SPCPUCycleData DefaultData => m_DefaultData;

	public string Name => s_Name;

	public string Description => SPResource.GetString(SPGlobal.ServerCulture, "SPCPUCycleCounterDescription");

	public object Value => m_TotalCycles;

	public string ValueFieldName => "CpuCycles";

	public object ValueInMS => MillisecondsFromCycles(m_TotalCycles);

	public bool ValueIsExcessive => m_TotalCycles > m_MaxValue;

	bool ISPRTScopedPerformanceMonitor.ValueIsEgregious => m_TotalCycles > Math.Max(250L, m_MaxValue * 5);

	internal SPMonitoredScope OwnerScope
	{
		get
		{
			return m_Scope;
		}
		set
		{
			if (m_Scope == null)
			{
				m_Scope = value;
				return;
			}
			ULS.SendTraceTag(6695004u, ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Unexpected, "This CPU counter has already an owner scope : {0}. Owner Scope can only be set once, it is wrong to reuse this counter with other monitored scope: {1}", $"(Name={m_Scope.Name}, ScopeId={m_Scope.ScopeId})", $"(Name={value.Name}, ScopeId={value.ScopeId})");
		}
	}

	public IList<KeyValuePair<string, object>> NameValuePairs
	{
		get
		{
			List<KeyValuePair<string, object>> list = new List<KeyValuePair<string, object>>();
			list.Add(new KeyValuePair<string, object>("CPUCycles", Value));
			list.Add(new KeyValuePair<string, object>("CPUDuration", ValueInMS));
			return list;
		}
	}

	public string Namespace => "CPU";

	public string RenderValueForWeb()
	{
		return Value.ToString();
	}

	public void IncrementCycles(long cycles)
	{
		Interlocked.Add(ref m_TotalCycles, cycles);
	}

	public static long CyclesFromMilliseconds(long ms)
	{
		return ms * s_cyclesPerMillisecond;
	}

	public static long MillisecondsFromCycles(long cycles)
	{
		return cycles / s_cyclesPerMillisecond;
	}

	static SPCPUCycleCounter()
	{
		s_Name = SPResource.GetString(SPGlobal.ServerCulture, "SPCPUCycleCounterName");
		s_cyclesPerMillisecond = 3000000L;
		try
		{
			using RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("HARDWARE\\DESCRIPTION\\System\\CentralProcessor\\0");
			if (registryKey == null)
			{
				return;
			}
			long num = 0L;
			object value = registryKey.GetValue("~MHz");
			if (value != null)
			{
				num = Convert.ToInt64(value, CultureInfo.InvariantCulture);
			}
			else
			{
				value = registryKey.GetValue("ProcessorNameString");
				if (value != null)
				{
					string text = (string)value;
					string[] array = text.Split(' ');
					ULS.SendTraceTag(2397410u, ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Medium, "Processor speed reg key: {0}", text);
					if (array != null)
					{
						for (int i = 0; i < array.Length - 1; i++)
						{
							if (array[i] == "@")
							{
								string text2 = array[i + 1];
								ULS.SendTraceTag(2397411u, ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Verbose, "Processor speed string with GHz: {0}", text2);
								int length;
								if ((length = text2.IndexOf("GHz", StringComparison.OrdinalIgnoreCase)) > 0)
								{
									ULS.SendTraceTag(2397440u, ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Verbose, "Processor speed string before cast: {0}", text2.Substring(0, length));
									decimal num2 = Convert.ToDecimal(text2.Substring(0, length), CultureInfo.InvariantCulture);
									num = Convert.ToInt64(num2 * 1000m);
								}
							}
						}
					}
				}
			}
			if (num > 1000 && num < 5000)
			{
				ULS.SendTraceTag(2397441u, ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Medium, "Processor speed: {0}", num);
				s_cyclesPerMillisecond = num * 1000;
			}
			else
			{
				ULS.SendTraceTag(1869655u, ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Unexpected, "Ignoring weird value for processor speed: {0}", num);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869656u, ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Unexpected, "SPCPUCycleCounter static constructor exception ({0}); probably no processor speed value", ex.Message);
		}
	}

	public SPCPUCycleCounter()
		: this(long.MaxValue)
	{
	}

	public SPCPUCycleCounter(long maxValue)
	{
		m_MaxValue = maxValue;
		m_DefaultData = new SPCPUCycleData(this);
	}

	public void Dispose()
	{
		m_DefaultData.Dispose(checkThreadId: false);
	}
}
