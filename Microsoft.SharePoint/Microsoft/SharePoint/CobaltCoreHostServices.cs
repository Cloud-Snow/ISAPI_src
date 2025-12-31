using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Cobalt;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class CobaltCoreHostServices : HostServices
{
	private class LogConfigImpl : LogConfig
	{
		private readonly bool[] _levelCache;

		private bool _levelCacheValid;

		private readonly Stopwatch _stopwatch;

		public LogConfigImpl()
		{
			_stopwatch = new Stopwatch();
			_stopwatch.Start();
			_levelCache = new bool[8];
		}

		public override bool IsEnabled(Log.Tag tag, Log.Level level)
		{
			if (_stopwatch.ElapsedMilliseconds > 5000)
			{
				CacheLevels();
				_stopwatch.Restart();
			}
			if (_levelCacheValid)
			{
				if ((int)level >= _levelCache.Length)
				{
					return false;
				}
				return LogOverrides.IsTagEnabled(tag) ?? _levelCache[(uint)level];
			}
			return ULS.ShouldTrace(ULSCat.msoulscat_WSS_Cobalt, UlsFromCobaltLevel(level));
		}

		private void CacheLevels()
		{
			for (Log.Level level = Log.Level.Always; level <= Log.Level.Max; level++)
			{
				_levelCache[(uint)level] = ULS.ShouldTrace(ULSCat.msoulscat_WSS_Cobalt, UlsFromCobaltLevel(level));
			}
			_levelCacheValid = !_levelCache[6];
		}
	}

	private class LogWriterImpl : DefaultLogWriter
	{
		private Stack<Tuple<SPMonitoredScope, uint>> _monitoredScopes = new Stack<Tuple<SPMonitoredScope, uint>>();

		public LogWriterImpl(LogConfig config)
			: base(config)
		{
		}

		protected override void OnDerivedBeginScope(LogParams logParams, string originalLabel, string formattedLabel)
		{
			if (logParams.Flags.HasFlag(Log.LogFlags.MonitoredScope))
			{
				SPMonitoredScope item = new SPMonitoredScope(originalLabel, TraceSeverityFromCobaltLevel(logParams.Level), new SPRequestUsageCounter(), new SPSqlQueryCounter(), new SPMemoryCounter(SPCoordinatedStreamBufferFactory.LargestMemoryBufferedFile), new SPCPUCycleCounter(), new SPExecutionTimeCounter(500u));
				_monitoredScopes.Push(new Tuple<SPMonitoredScope, uint>(item, logParams.TagId));
			}
			WriteToUls(logParams, formattedLabel);
		}

		protected override void OnDerivedEndScope(LogParams logParams, string endScopeDetails)
		{
			if (logParams.Flags.HasFlag(Log.LogFlags.MonitoredScope))
			{
				if (_monitoredScopes.Count > 0)
				{
					Tuple<SPMonitoredScope, uint> tuple = _monitoredScopes.Pop();
					if (tuple.Item2 != logParams.TagId)
					{
						ULS.SendTraceTag(7443981u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Monitorable, $"Nesting error for Cobalt scopes. Closing scope tag={logParams.TagId}, Expected={tuple.Item2}");
					}
					tuple.Item1.Dispose();
				}
				else
				{
					ULS.SendTraceTag(7443982u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Monitorable, $"Nesting error for Cobalt scopes. Unexpected closing scope tag={logParams.TagId}");
				}
			}
			WriteToUls(logParams, endScopeDetails);
		}

		protected override void OnDerivedWriteMessage(LogParams logParams, string message)
		{
			WriteToUls(logParams, message);
		}

		private void WriteToUls(LogParams logParams, string message)
		{
			uint num = logParams.TagId;
			if (num == 0)
			{
				num = 316810u;
			}
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("|");
			stringBuilder.Append(message);
			ULSTraceLevel uLSTraceLevel = UlsFromCobaltLevel(logParams.Level);
			if (uLSTraceLevel > ULSTraceLevel.Medium && LogOverrides.IsTagEnabled(logParams.Tag) == true)
			{
				uLSTraceLevel = ULSTraceLevel.Medium;
			}
			ULS.SendTraceTag(num, ULSCat.msoulscat_WSS_Cobalt, uLSTraceLevel, stringBuilder.ToString());
		}
	}

	private static class LogOverrides
	{
		public static bool? IsTagEnabled(Log.Tag tag)
		{
			bool? result = null;
			try
			{
				GetLogTagOverrides(tag, out var enableTagOverride, out var disableTagOverride);
				if (disableTagOverride)
				{
					result = false;
					return result;
				}
				if (enableTagOverride)
				{
					result = true;
					return result;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7640225u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Unexpected, "Checking Cobalt Log Tag overrides threw exception '{0}', stack: {1}", ex.Message, ex.StackTrace);
			}
			return result;
		}

		private static void GetLogTagOverrides(Log.Tag tag, out bool enableTagOverride, out bool disableTagOverride)
		{
			GetLogTagOverrideFlags(tag, out var enableTagFlag, out var disableTagFlag);
			enableTagOverride = SPFarm.CheckFlag(enableTagFlag);
			disableTagOverride = SPFarm.CheckFlag(disableTagFlag);
		}

		private static void GetLogTagOverrideFlags(Log.Tag tag, out ServerDebugFlags enableTagFlag, out ServerDebugFlags disableTagFlag)
		{
			enableTagFlag = (ServerDebugFlags)checked((int)(2u * unchecked((uint)tag) + 27000));
			disableTagFlag = (ServerDebugFlags)checked((int)(2u * unchecked((uint)tag) + 27000 + 1));
		}
	}

	private readonly LogWriterImpl _logWriter = new LogWriterImpl(new LogConfigImpl());

	private static volatile CobaltCoreHostServices _instance;

	private static object _syncRoot = new object();

	public static CobaltCoreHostServices Instance
	{
		get
		{
			if (_instance == null)
			{
				lock (_syncRoot)
				{
					if (_instance == null)
					{
						_instance = new CobaltCoreHostServices();
					}
				}
			}
			return _instance;
		}
	}

	public override LogWriter LogWriter => _logWriter;

	public override long SizeToTransitionToHostTemporaryBytes => SPCoordinatedStreamBufferFactory.LargestMemoryBufferedFile;

	public override DisposalEscrow HostEscrow => PushDisposalEscrow.Current;

	public override long LargestMemoryBuffer => SPCoordinatedStreamBufferFactory.FileReadChunkSize;

	public override void WriteLoggingFailure(string message)
	{
		ULS.SendTraceTag(7206465u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Unexpected, message);
	}

	public override ResourceMonitor CreateResourceMonitor(uint tagid, string scopeName)
	{
		return new CobaltResourceMonitorImpl(tagid, scopeName);
	}

	public override Bytes AllocateTemporaryBytes(long initialCapacity, DisposalEscrow disposal)
	{
		if (disposal == null)
		{
			if (Log.IsEnabled(Log.Tag.Host, Log.Level.Info))
			{
				Log.Write(Log.Tag.Host, Log.Level.Info, "Failed to allocate through the host at {0}", new StackTrace(1));
			}
			return null;
		}
		SPCoordinatedStreamBuffer sPCoordinatedStreamBuffer = new SPCoordinatedStreamBufferOnFile(initialCapacity);
		sPCoordinatedStreamBuffer.SetFullFileFilled();
		Stream stream = sPCoordinatedStreamBuffer.GetStream();
		disposal.Add(stream);
		return new BytesFromStream(new System.IO.BufferedStream(stream));
	}

	public override Bytes AllocateTemporaryBytes(long initialCapacity)
	{
		return AllocateTemporaryBytes(initialCapacity, PushDisposalEscrow.Current);
	}

	public void CompleteRequestWithError(Request request, Exception e)
	{
		Error completedWithError = MapExceptionToCobaltError(e, request);
		ULS.SendTraceTag(1644383u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Partition request failed with exception: {0} Stack: {1}", e.Message, e.StackTrace);
		if (!request.Completed)
		{
			request.SetCompletedWithError(completedWithError);
		}
	}

	public override Error MapExceptionToCobaltError(Exception e)
	{
		return MapExceptionToCobaltError(e, null);
	}

	public override Error MapExceptionToCobaltError(Exception e, Request request)
	{
		SPException ex = e as SPException;
		COMException ex2 = e as COMException;
		Error error = null;
		string text = null;
		int hresult;
		if (ex != null)
		{
			if (e.InnerException is ErrorException ex3)
			{
				error = ex3.Error;
			}
			text = ex.ToString();
			hresult = ex.ErrorCode;
		}
		else if (ex2 != null)
		{
			text = ex2.ToString();
			hresult = ex2.ErrorCode;
		}
		else
		{
			text = e.ToString();
			hresult = Marshal.GetHRForException(e);
		}
		if (error == null)
		{
			error = CobaltUtils.MapHResultToCobaltError(hresult, text, request);
		}
		ULS.SendTraceTag(2417160u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Mapping Store error to Cobalt error. [Store Error: {0}][Cobalt Error: {1}]", text, error);
		return error;
	}

	private static ULSTraceLevel UlsFromCobaltLevel(Log.Level level)
	{
		switch (level)
		{
		case Log.Level.Always:
		case Log.Level.Critical:
			return ULSTraceLevel.Unexpected;
		case Log.Level.Error:
		case Log.Level.Warning:
			return ULSTraceLevel.Monitorable;
		case Log.Level.Info:
			return ULSTraceLevel.Medium;
		case Log.Level.Verbose:
			return ULSTraceLevel.Verbose;
		case Log.Level.VerboseEx:
			return ULSTraceLevel.VerboseEx;
		case Log.Level.Max:
			return ULSTraceLevel.VerboseEx;
		default:
			return ULSTraceLevel.High;
		}
	}

	private static TraceSeverity TraceSeverityFromCobaltLevel(Log.Level level)
	{
		switch (level)
		{
		case Log.Level.Always:
		case Log.Level.Critical:
			return TraceSeverity.Unexpected;
		case Log.Level.Error:
		case Log.Level.Warning:
			return TraceSeverity.Monitorable;
		case Log.Level.Info:
			return TraceSeverity.Medium;
		case Log.Level.Verbose:
			return TraceSeverity.Verbose;
		case Log.Level.VerboseEx:
		case Log.Level.Max:
			return TraceSeverity.VerboseEx;
		default:
			return TraceSeverity.High;
		}
	}
}
