using System;
using System.Collections.Generic;
using System.Threading;
using BihConsumerInterop;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Query;

internal class AsynchronousQueryLogger
{
	private const int _CheckLoggingIntervalInMilliseconds = 300000;

	private const int _MaxQueueLength = 1000;

	private const long m_PageImpressionIdAllocationSize = 1000L;

	private static Microsoft.Office.Server.Search.Query.AsynchronousQueryLogger _Logger;

	private static object _InstanceCreatorLock = null;

	private AutoResetEvent _SendLogsEvent;

	private ThreadSafeList<Microsoft.Office.Server.Search.Query.AsynchronousQueryLogQueueItem> _LogQueue;

	private Random _RandomGen = new Random();

	private ThreadSafeList<Microsoft.Office.Server.Search.Query.AsynchronousPageImpressionQueueItem> _PageImpressionQueue;

	private long m_nextPageImpressionId;

	private long m_idsPageImpressionAllocated;

	private object m_idPageImpressionSync = new object();

	private HashSet<SearchServiceApplication> m_SettingsUpdateRequired = new HashSet<SearchServiceApplication>();

	private Microsoft.Office.Server.Search.Query.QueryLogDailyLimit m_PageImpressionDailyLimit = new Microsoft.Office.Server.Search.Query.QueryLogDailyLimit();

	private Microsoft.Office.Server.Search.Administration.CrcComputation crc = new Microsoft.Office.Server.Search.Administration.CrcComputation();

	private ThreadSafeList<Microsoft.Office.Server.Search.Query.AsynchronousPageClickQueueItem> _PageClickQueue;

	private static BihConsumerInterop.BihConsumerRetail bihConsumer = new BihConsumerInterop.BihConsumerRetail("", "AsyncQueryLogger");

	private static object InstanceCreatorLock
	{
		get
		{
			if (_InstanceCreatorLock == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref _InstanceCreatorLock, value, null);
			}
			return _InstanceCreatorLock;
		}
	}

	private static int MaxQueueLength
	{
		get
		{
			BihConsumerInterop.BehaviorPointData behaviorPointData = bihConsumer.BehaveAndGetData("AsyncQueryLogger_MaxQueueLength");
			if (behaviorPointData != null && behaviorPointData.IntData.HasValue)
			{
				return behaviorPointData.IntData.Value;
			}
			return 1000;
		}
	}

	private AsynchronousQueryLogger()
	{
		_LogQueue = new ThreadSafeList<Microsoft.Office.Server.Search.Query.AsynchronousQueryLogQueueItem>(50);
		_PageImpressionQueue = new ThreadSafeList<Microsoft.Office.Server.Search.Query.AsynchronousPageImpressionQueueItem>(50);
		crc.InitInternalTables();
		_PageClickQueue = new ThreadSafeList<Microsoft.Office.Server.Search.Query.AsynchronousPageClickQueueItem>(50);
		StartThread();
	}

	private static bool IsQueryLoggingEnabled(SearchServiceApplicationInfo searchServiceApplicationInfo)
	{
		return searchServiceApplicationInfo?.QueryLoggingEnabled ?? false;
	}

	private void StartThread()
	{
		if (_SendLogsEvent != null)
		{
			throw new ArgumentException("AsynchronousQueryLogger::StartThread - _SendLogsEvent is non null and it should be null");
		}
		_SendLogsEvent = new AutoResetEvent(initialState: false);
		ThreadStart start = LoggingThreadRoutine;
		Thread thread = new Thread(start);
		thread.Name = "AsynchronousQueryLoggingThread";
		thread.IsBackground = true;
		ULS.SendTraceTag(1702442859u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx, "Starting the {0} thread to do query logging.", thread.Name);
		thread.Start();
	}

	private void LoggingThreadRoutine()
	{
		ULS.SendTraceTag(1702442860u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx, "AsynchronousQueryLogger logging thread started.");
		while (true)
		{
			if (_SendLogsEvent == null)
			{
				ULS.SendTraceTag(1702442861u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "AsynchronousQueryLogger::LoggingThreadRoutine _SendLogsEvent is null. Aborting the thread.");
				Thread.CurrentThread.Abort();
			}
			try
			{
				ULS.SendTraceTag(1702442862u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx, "AsynchronousQueryLogger logging thread will wait for _SendLogsEvent to signal.");
				if (_SendLogsEvent.WaitOne(300000, exitContext: false))
				{
					ULS.SendTraceTag(1702442863u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx, "AsynchronousQueryLogger logging thread was explicitly signalled.");
				}
				else
				{
					ULS.SendTraceTag(1702442864u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx, "AsynchronousQueryLogger logging thread timed out waiting for signal. Performing logging now.");
				}
				LogEnqueuedQueries();
			}
			catch (ThreadAbortException ex)
			{
				ULS.SendTraceTag(1702442865u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx, "The logging thread for the AsynchronousQueryLogger has failed unexpectedly. The logging thread will continue again at the next interval. The following exception was thrown: {0}", ex.ToString());
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1702442866u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "The logging thread for the AsynchronousQueryLogger has failed unexpectedly. The logging thread will continue again at the next interval. The following exception was thrown: {0}", ex2.ToString());
			}
		}
	}

	private void LogEnqueuedQueries()
	{
		lock (m_SettingsUpdateRequired)
		{
			try
			{
				foreach (SearchServiceApplication item in m_SettingsUpdateRequired)
				{
					item.QueryLogSettings.Refresh();
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2233671u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "AsynchronousQueryLogger::LogEnqueuedQueries caught an exception while updating query settings. {0}", ex.ToString());
			}
			m_SettingsUpdateRequired.Clear();
		}
		LogQueryInfo();
		LogPageImpression();
		LogPageClick();
	}

	private void AddToRequireUpdate(SearchServiceApplication ssa)
	{
		if (m_SettingsUpdateRequired.Contains(ssa))
		{
			return;
		}
		lock (m_SettingsUpdateRequired)
		{
			if (!m_SettingsUpdateRequired.Contains(ssa))
			{
				m_SettingsUpdateRequired.Add(ssa);
			}
		}
	}

	private void LogQueryInfo()
	{
		for (int i = 0; i < _LogQueue.Count; i++)
		{
			Microsoft.Office.Server.Search.Query.AsynchronousQueryLogQueueItem currentItem = _LogQueue[i];
			if (currentItem == null)
			{
				continue;
			}
			if (currentItem.SearchProxy == null)
			{
				_LogQueue[i] = null;
				continue;
			}
			string resultsUrl = currentItem.QueryInfo.ResultsUrl;
			currentItem.QueryInfo.ResultsUrl = (string.IsNullOrEmpty(resultsUrl) ? string.Empty : new Uri(resultsUrl).GetLeftPart(UriPartial.Path));
			SearchServiceApplicationInfo searchInfo = null;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				searchInfo = currentItem.SearchProxy.GetSearchServiceApplicationInfo();
			});
			if (string.IsNullOrEmpty(currentItem.QueryInfo.SearchServiceApplicationID) || string.Equals(currentItem.QueryInfo.SearchServiceApplicationID, Guid.Empty.ToString(), StringComparison.Ordinal))
			{
				currentItem.QueryInfo.SearchServiceApplicationID = searchInfo.SearchServiceApplicationId.ToString();
			}
			try
			{
				if (IsQueryLoggingEnabled(searchInfo))
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						currentItem.SearchProxy.RecordClick(currentItem.QueryInfo);
					});
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1702442867u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "AsynchronousQueryLogger::LogQueryInfo Caught an exception while recording the query. {0}", ex.ToString());
			}
			_LogQueue[i] = null;
		}
		bool flag = true;
		while (flag)
		{
			flag = _LogQueue.Remove(null);
		}
	}

	private void LogPageImpression()
	{
		for (int i = 0; i < _PageImpressionQueue.Count; i++)
		{
			Microsoft.Office.Server.Search.Query.AsynchronousPageImpressionQueueItem currentItem = _PageImpressionQueue[i];
			if (currentItem == null)
			{
				continue;
			}
			if (currentItem.SearchApp == null)
			{
				_PageImpressionQueue[i] = null;
				continue;
			}
			try
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					if (currentItem.SearchApp.QueryLogSettings.QLogEnabled)
					{
						Microsoft.Office.Server.Search.Query.QueryLogger.RecordPageImpression(currentItem.SearchApp, currentItem.PageImpression, currentItem.PageImpressionInfo);
					}
				});
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(591372u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "AsynchronousQueryLogger::LogPageImpression Caught an exception while recording the query. {0}", ex.ToString());
			}
			_PageImpressionQueue[i] = null;
		}
		bool flag = true;
		while (flag)
		{
			flag = _PageImpressionQueue.Remove(null);
		}
	}

	private void LogPageClick()
	{
		for (int i = 0; i < _PageClickQueue.Count; i++)
		{
			Microsoft.Office.Server.Search.Query.AsynchronousPageClickQueueItem currentItem = _PageClickQueue[i];
			if (currentItem == null)
			{
				continue;
			}
			if (currentItem.SearchProxy == null)
			{
				_PageClickQueue[i] = null;
				continue;
			}
			SearchServiceApplicationInfo searchInfo = null;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				searchInfo = currentItem.SearchProxy.GetSearchServiceApplicationInfo();
			});
			try
			{
				if (IsQueryLoggingEnabled(searchInfo))
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						currentItem.SearchProxy.RecordPageClick(currentItem.ClickInfo, currentItem.Immediacy);
					});
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(591373u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "AsynchronousQueryLogger::LogPageClick Caught an exception while recording the click. {0}", ex.ToString());
			}
			_PageClickQueue[i] = null;
		}
		bool flag = true;
		while (flag)
		{
			flag = _PageClickQueue.Remove(null);
		}
	}

	public static Microsoft.Office.Server.Search.Query.AsynchronousQueryLogger GetInstance()
	{
		if (_Logger == null)
		{
			lock (InstanceCreatorLock)
			{
				if (_Logger == null)
				{
					_Logger = new Microsoft.Office.Server.Search.Query.AsynchronousQueryLogger();
				}
			}
		}
		return _Logger;
	}

	public void RecordQuery(QueryInfo queryInfo, SearchServiceApplicationProxy searchProxy)
	{
		using (new SPMonitoredScope("RecordQuery"))
		{
			try
			{
				using (new SPMonitoredScope("EnqueueRecordQuery"))
				{
					EnqueueRecordQuery(this, queryInfo, searchProxy);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1702442869u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "AsynchronousQueryLogger::RecordQuery Caught an exception while recording the query using EnqueuRecordQuery. {0}", ex.ToString());
			}
		}
	}

	public PageImpressionInfo RecordPageImpression(QueryLogPageImpression pageImpression, SearchServiceApplication searchApp)
	{
		PageImpressionInfo pageImpressionInfo = AllocatePageImpression(searchApp, pageImpression.TenantId);
		if (pageImpressionInfo != null)
		{
			RecordPageImpression(pageImpression, pageImpressionInfo, searchApp);
		}
		return pageImpressionInfo;
	}

	internal PageImpressionInfo AllocatePageImpression(SearchServiceApplication searchApp, Guid tenantId)
	{
		PageImpressionInfo result = null;
		try
		{
			AddToRequireUpdate(searchApp);
			if (searchApp.QueryLogSettings.LoggingPercent <= 0)
			{
				return null;
			}
			if (searchApp.QueryLogSettings.LoggingPercent < 100)
			{
				int num = _RandomGen.Next(100);
				if (num >= searchApp.QueryLogSettings.LoggingPercent)
				{
					ULS.SendTraceTag(2140128u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "AsynchronousQueryLogger::AllocatePageImpression query logging is skipped because logging percent.");
					return null;
				}
			}
			result = GetPageImpressionId(searchApp, tenantId);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2140129u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "AsynchronousQueryLogger::AllocatePageImpression Caught an exception while recording the query using EnqueuePageImpression. {0}", ex.ToString());
		}
		return result;
	}

	internal PageImpressionInfo RecordPageImpression(QueryLogPageImpression pageImpression, PageImpressionInfo pageImpressionInfo, SearchServiceApplication searchApp)
	{
		if (pageImpressionInfo == null)
		{
			return null;
		}
		using (new SPMonitoredScope("RecordPageImpression"))
		{
			try
			{
				using (new SPMonitoredScope("RecordPageImpression"))
				{
					pageImpressionInfo.PartitionBucket = Microsoft.Office.Server.Search.Query.QueryLogUtility.GetPartitionBucket(crc, pageImpression.QueryString, pageImpression.LCID);
					EnqueuePageImpression(this, pageImpression, pageImpressionInfo, searchApp);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2140130u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "RecordPageImpression::RecordPageImpression Caught an exception while recording the query using EnqueuePageImpression. {0}", ex.ToString());
			}
		}
		return pageImpressionInfo;
	}

	private PageImpressionInfo GetPageImpressionId(SearchServiceApplication searchApp, Guid tenantId)
	{
		if (m_PageImpressionDailyLimit.IsLimitExceeded(searchApp.QueryLogSettings.TenantDailyLimit, tenantId))
		{
			return null;
		}
		lock (m_idPageImpressionSync)
		{
			if (m_idsPageImpressionAllocated <= 0)
			{
				m_nextPageImpressionId = Microsoft.Office.Server.Search.Query.QueryLogUtility.AllocatePageImpressionIds(searchApp, 1000L);
				m_idsPageImpressionAllocated = 1000L;
			}
			PageImpressionInfo pageImpressionInfo = new PageImpressionInfo();
			m_idsPageImpressionAllocated--;
			pageImpressionInfo.PageImpressionId = m_nextPageImpressionId++;
			return pageImpressionInfo;
		}
	}

	public void RecordPageClick(QueryLogPageClick clickInfo, QueryLogImmediacyInfo immediacy, ISearchQueryServiceApplication searchProxy, Guid tenantId)
	{
		using (new SPMonitoredScope("RecordPageClick"))
		{
			try
			{
				using (new SPMonitoredScope("EnqueuePageClick"))
				{
					EnqueuePageClick(this, clickInfo, immediacy, searchProxy, tenantId);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(591375u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "AsynchronousQueryLogger::RecordPageClick Caught an exception while recording the query using EnqueuePageClick. {0}", ex.ToString());
			}
		}
	}

	public void Flush()
	{
		_SendLogsEvent.Set();
	}

	internal static void EnqueueRecordQuery(Microsoft.Office.Server.Search.Query.AsynchronousQueryLogger logger, QueryInfo queryInfo, SearchServiceApplicationProxy searchProxy)
	{
		if (searchProxy == null)
		{
			ULS.SendTraceTag(1702442871u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "searchProxy is null. So cannot log");
			return;
		}
		if (queryInfo == null)
		{
			ULS.SendTraceTag(1702442872u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "queryInfo is null. So cannot log");
			return;
		}
		logger._LogQueue.Add(new Microsoft.Office.Server.Search.Query.AsynchronousQueryLogQueueItem(searchProxy, queryInfo));
		if (logger._LogQueue.Count >= MaxQueueLength)
		{
			logger.Flush();
		}
	}

	internal static void EnqueuePageImpression(Microsoft.Office.Server.Search.Query.AsynchronousQueryLogger logger, QueryLogPageImpression pageImpression, PageImpressionInfo pageImpressionInfo, SearchServiceApplication searchApp)
	{
		if (searchApp == null)
		{
			ULS.SendTraceTag(591376u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "searchApp is null. So cannot log");
			return;
		}
		if (pageImpression == null)
		{
			ULS.SendTraceTag(591377u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "pageImpression is null. So cannot log");
			return;
		}
		if (pageImpressionInfo == null)
		{
			ULS.SendTraceTag(591378u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "pageImpressionInfo is null. So cannot log");
			return;
		}
		logger._PageImpressionQueue.Add(new Microsoft.Office.Server.Search.Query.AsynchronousPageImpressionQueueItem(searchApp, pageImpression, pageImpressionInfo));
		if (logger._PageImpressionQueue.Count >= MaxQueueLength)
		{
			logger.Flush();
		}
	}

	internal static void EnqueuePageClick(Microsoft.Office.Server.Search.Query.AsynchronousQueryLogger logger, QueryLogPageClick clickInfo, QueryLogImmediacyInfo immediacy, ISearchQueryServiceApplication searchProxy, Guid tenantId)
	{
		if (searchProxy == null)
		{
			ULS.SendTraceTag(591379u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "searchProxy is null. So cannot log");
			return;
		}
		if (clickInfo == null)
		{
			ULS.SendTraceTag(591380u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "clickInfo is null. So cannot log");
			return;
		}
		if (clickInfo.ClickTime == DateTime.MinValue)
		{
			clickInfo.ClickTime = DateTime.Now;
		}
		clickInfo.TenantId = tenantId;
		logger._PageClickQueue.Add(new Microsoft.Office.Server.Search.Query.AsynchronousPageClickQueueItem(searchProxy, clickInfo, immediacy));
		if (logger._PageClickQueue.Count >= MaxQueueLength)
		{
			logger.Flush();
		}
	}
}
