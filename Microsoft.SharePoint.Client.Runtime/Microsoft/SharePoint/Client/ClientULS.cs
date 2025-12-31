#define TRACE
using System.Diagnostics;

namespace Microsoft.SharePoint.Client;

internal static class ClientULS
{
	private static object s_lock = new object();

	private static TraceSource s_authTraceSource;

	private static TraceSource s_requestTraceSource;

	private static TraceSource s_generalTraceSource;

	private static TraceSource AuthTraceSource
	{
		get
		{
			if (s_authTraceSource == null)
			{
				lock (s_lock)
				{
					if (s_authTraceSource == null)
					{
						s_authTraceSource = new TraceSource("CSOMAuth");
					}
				}
			}
			return s_authTraceSource;
		}
	}

	private static TraceSource RequestTraceSource
	{
		get
		{
			if (s_requestTraceSource == null)
			{
				lock (s_lock)
				{
					if (s_requestTraceSource == null)
					{
						s_requestTraceSource = new TraceSource("CSOMRequest");
					}
				}
			}
			return s_requestTraceSource;
		}
	}

	private static TraceSource GeneralTraceSource
	{
		get
		{
			if (s_generalTraceSource == null)
			{
				lock (s_lock)
				{
					if (s_generalTraceSource == null)
					{
						s_generalTraceSource = new TraceSource("CSOMGeneral");
					}
				}
			}
			return s_generalTraceSource;
		}
	}

	internal static void SendTraceTag(uint tagId, ClientTraceCategory category, ClientTraceLevel traceLevel, string format, params object[] args)
	{
		(category switch
		{
			ClientTraceCategory.Authentication => AuthTraceSource, 
			ClientTraceCategory.Request => RequestTraceSource, 
			_ => GeneralTraceSource, 
		}).TraceEvent(traceLevel switch
		{
			ClientTraceLevel.High => TraceEventType.Error, 
			ClientTraceLevel.Medium => TraceEventType.Information, 
			_ => TraceEventType.Verbose, 
		}, (int)tagId, format, args);
	}
}
