using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.Logging;

internal static class Log
{
	private static ILogger logObject;

	private static readonly object logLock = new object();

	public static ILogger Logger
	{
		get
		{
			lock (logLock)
			{
				if (logObject == null)
				{
					logObject = new NullLogger();
				}
				return logObject;
			}
		}
		set
		{
			lock (logLock)
			{
				logObject = value;
			}
		}
	}

	public static string GetLocalTimestamp()
	{
		DateTime now = DateTime.Now;
		string text = string.Format("{0}-{1}-{2} {3}:{4}:{5}", now.Year, now.Month.ToString("00"), now.Day.ToString("00"), now.Hour.ToString("00"), now.Minute.ToString("00"), now.Second.ToString("00"));
		return text + "." + now.Millisecond.ToString("000");
	}
}
