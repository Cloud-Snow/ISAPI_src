using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Performance;

internal sealed class PerformanceCounter : IDisposable
{
	public const int MAX_COUNTER_NAME = 1024;

	public const int MAX_CATEGORY_NAME = 1024;

	public const int MAX_INSTANCE_NAME = 1024;

	public const int MAX_COUNTER_PATH = 2048;

	private Microsoft.Office.Server.Search.Performance.Pdh.PDH_COUNTER_PATH_ELEMENTS m_Elements = new Microsoft.Office.Server.Search.Performance.Pdh.PDH_COUNTER_PATH_ELEMENTS();

	private Microsoft.Office.Server.Search.Performance.Pdh.PerformanceCounterQuerySafeHandle m_Query;

	private List<Microsoft.Office.Server.Search.Performance.Pdh.PerformanceCounterSafeHandle> m_Counters = new List<Microsoft.Office.Server.Search.Performance.Pdh.PerformanceCounterSafeHandle>();

	private bool m_FinalizeSuppressed;

	private bool m_IsInitializationSuccessful;

	private string m_fullPath;

	public string CategoryName
	{
		get
		{
			return m_Elements.szObjectName;
		}
		set
		{
			m_Elements.szObjectName = value;
		}
	}

	public bool IsInitializationSuccessful => m_IsInitializationSuccessful;

	public string CounterName
	{
		get
		{
			return m_Elements.szCounterName;
		}
		set
		{
			m_Elements.szCounterName = value;
		}
	}

	public string InstanceName
	{
		get
		{
			return m_Elements.szInstanceName;
		}
		set
		{
			m_Elements.szInstanceName = value;
		}
	}

	public string MachineName
	{
		get
		{
			if (m_Elements.szMachineName != null)
			{
				return m_Elements.szMachineName;
			}
			return Environment.MachineName;
		}
		set
		{
			m_Elements.szMachineName = value;
		}
	}

	public string FullPath
	{
		get
		{
			if (m_fullPath == null)
			{
				m_fullPath = string.Format(CultureInfo.InvariantCulture, "\\{0}\\{1}\\{2}\\{3}", MachineName, CategoryName, InstanceName, CounterName);
			}
			return m_fullPath;
		}
	}

	public PerformanceCounter()
		: this(null, null)
	{
	}

	public PerformanceCounter(string categoryName, string counterName)
		: this(categoryName, counterName, null)
	{
	}

	public PerformanceCounter(string categoryName, string counterName, string instanceName)
		: this(categoryName, counterName, instanceName, null)
	{
	}

	public PerformanceCounter(string categoryName, string counterName, string instanceName, string machineName)
	{
		CategoryName = categoryName;
		CounterName = counterName;
		InstanceName = instanceName;
		MachineName = machineName;
	}

	internal float NextValue(int retry, int retryInterval)
	{
		return NextValue(retry, retryInterval, initialize: true);
	}

	internal float NextValue(int retry, int retryInterval, bool initialize)
	{
		if (initialize)
		{
			Initialize();
		}
		Microsoft.Office.Server.Search.Performance.Pdh.CheckReturnValue(Microsoft.Office.Server.Search.Performance.Pdh.UnsafeNativeMethods.PdhCollectQueryData(m_Query));
		int lpdwType;
		Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE pValue;
		Microsoft.Office.Server.Search.Performance.Pdh.PDH_STATUS pDH_STATUS = Microsoft.Office.Server.Search.Performance.Pdh.UnsafeNativeMethods.PdhGetFormattedCounterValue(m_Counters[0], Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_DOUBLE | Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_NOSCALE | Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_NOCAP100, out lpdwType, out pValue);
		while (pDH_STATUS != Microsoft.Office.Server.Search.Performance.Pdh.PDH_STATUS.PDH_CSTATUS_VALID_DATA && 0 < retry--)
		{
			Thread.Sleep(retryInterval);
			Microsoft.Office.Server.Search.Performance.Pdh.CheckReturnValue(Microsoft.Office.Server.Search.Performance.Pdh.UnsafeNativeMethods.PdhCollectQueryData(m_Query));
			pDH_STATUS = Microsoft.Office.Server.Search.Performance.Pdh.UnsafeNativeMethods.PdhGetFormattedCounterValue(m_Counters[0], Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_DOUBLE | Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_NOSCALE | Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_NOCAP100, out lpdwType, out pValue);
		}
		Microsoft.Office.Server.Search.Performance.Pdh.CheckReturnValue(pDH_STATUS);
		return (float)pValue.Value.doubleValue;
	}

	public float NextValue()
	{
		return NextValue(0, 0);
	}

	public Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE_ITEM[] NextValues(int retry, int retryInterval)
	{
		Initialize();
		Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE_ITEM[] counterItems;
		Microsoft.Office.Server.Search.Performance.Pdh.PDH_STATUS valueArray = getValueArray(out counterItems);
		while (valueArray != Microsoft.Office.Server.Search.Performance.Pdh.PDH_STATUS.PDH_CSTATUS_VALID_DATA && 0 < retry--)
		{
			Thread.Sleep(retryInterval);
			valueArray = getValueArray(out counterItems);
		}
		Microsoft.Office.Server.Search.Performance.Pdh.CheckReturnValue(valueArray);
		List<string> list = new List<string>(counterItems.Length);
		Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE_ITEM[] array = counterItems;
		for (int i = 0; i < array.Length; i++)
		{
			Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE_ITEM pDH_FMT_COUNTERVALUE_ITEM = array[i];
			list.Add(pDH_FMT_COUNTERVALUE_ITEM.szName);
		}
		list = Microsoft.Office.Server.Search.Performance.PerformanceCounterCategory.AppendSuffix(list);
		for (int j = 0; j < list.Count; j++)
		{
			counterItems[j].szName = list[j];
		}
		return counterItems;
	}

	private Microsoft.Office.Server.Search.Performance.Pdh.PDH_STATUS getValueArray(out Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE_ITEM[] counterItems)
	{
		Microsoft.Office.Server.Search.Performance.Pdh.CheckReturnValue(Microsoft.Office.Server.Search.Performance.Pdh.UnsafeNativeMethods.PdhCollectQueryData(m_Query));
		int lpdwBufferSize = 0;
		int lpdwBufferCount = 0;
		counterItems = new Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE_ITEM[0];
		Microsoft.Office.Server.Search.Performance.Pdh.PDH_STATUS pDH_STATUS = Microsoft.Office.Server.Search.Performance.Pdh.UnsafeNativeMethods.PdhGetFormattedCounterArray(m_Counters[0], Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_DOUBLE | Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_NOSCALE | Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_NOCAP100, out lpdwBufferSize, out lpdwBufferCount, IntPtr.Zero);
		if (pDH_STATUS == Microsoft.Office.Server.Search.Performance.Pdh.PDH_STATUS.PDH_MORE_DATA)
		{
			IntPtr intPtr = Marshal.AllocHGlobal(lpdwBufferSize);
			try
			{
				pDH_STATUS = Microsoft.Office.Server.Search.Performance.Pdh.UnsafeNativeMethods.PdhGetFormattedCounterArray(m_Counters[0], Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_DOUBLE | Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_NOSCALE | Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_TYPE.PDH_FMT_NOCAP100, out lpdwBufferSize, out lpdwBufferCount, intPtr);
				if (pDH_STATUS == Microsoft.Office.Server.Search.Performance.Pdh.PDH_STATUS.PDH_CSTATUS_VALID_DATA)
				{
					counterItems = new Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE_ITEM[lpdwBufferCount];
					for (int i = 0; i < lpdwBufferCount; i++)
					{
						IntPtr ptr = new IntPtr(intPtr.ToInt64() + i * Marshal.SizeOf(typeof(Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE_ITEM)));
						ref Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE_ITEM reference = ref counterItems[i];
						reference = (Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE_ITEM)Marshal.PtrToStructure(ptr, typeof(Microsoft.Office.Server.Search.Performance.Pdh.PDH_FMT_COUNTERVALUE_ITEM));
					}
				}
			}
			finally
			{
				Marshal.FreeHGlobal(intPtr);
			}
		}
		return pDH_STATUS;
	}

	public void Dispose()
	{
		Dispose(userRequested: true);
		GC.SuppressFinalize(this);
		m_FinalizeSuppressed = true;
	}

	private void Dispose(bool userRequested)
	{
		if (m_Counters != null)
		{
			foreach (Microsoft.Office.Server.Search.Performance.Pdh.PerformanceCounterSafeHandle counter in m_Counters)
			{
				counter.Dispose();
			}
			m_Counters.Clear();
		}
		if (m_Query != null)
		{
			m_Query.Dispose();
			m_Query = null;
		}
	}

	public void Close()
	{
		Dispose();
	}

	~PerformanceCounter()
	{
		ULS.SendTraceTag(2122583u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "PerformanceCounter {0} was not properly disposed.  This could cause excessive memory use.", CounterName);
		Close();
	}

	public bool Initialize()
	{
		return Initialize(checkForNoData: false);
	}

	public bool Initialize(bool checkForNoData)
	{
		m_IsInitializationSuccessful = false;
		if (m_Query == null)
		{
			Microsoft.Office.Server.Search.Performance.Pdh.CheckReturnValue(Microsoft.Office.Server.Search.Performance.Pdh.UnsafeNativeMethods.PdhOpenQuery(null, 0, out m_Query));
			int pcchBufferSize = 2048;
			StringBuilder stringBuilder = new StringBuilder(pcchBufferSize);
			Microsoft.Office.Server.Search.Performance.Pdh.CheckReturnValue(Microsoft.Office.Server.Search.Performance.Pdh.UnsafeNativeMethods.PdhMakeCounterPath(m_Elements, stringBuilder, ref pcchBufferSize, 0));
			Microsoft.Office.Server.Search.Performance.Pdh.CheckReturnValue(Microsoft.Office.Server.Search.Performance.Pdh.UnsafeNativeMethods.PdhAddEnglishCounter(m_Query, stringBuilder.ToString(), 0, out var phCounter));
			m_Counters.Add(phCounter);
			Microsoft.Office.Server.Search.Performance.Pdh.PDH_STATUS status = Microsoft.Office.Server.Search.Performance.Pdh.UnsafeNativeMethods.PdhCollectQueryData(m_Query);
			Microsoft.Office.Server.Search.Performance.Pdh.CheckReturnValue(status, throwOnError: false);
			if (checkForNoData && Microsoft.Office.Server.Search.Performance.Pdh.NoDataFound(status))
			{
				return false;
			}
			if (m_FinalizeSuppressed)
			{
				GC.ReRegisterForFinalize(this);
			}
		}
		m_IsInitializationSuccessful = true;
		return true;
	}
}
