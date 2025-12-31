using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.Logging;

internal abstract class AbstractLogger : ILogger
{
	public string ModuleName { get; set; }

	public LogLevel Threshold { get; set; }

	public bool TraceExceptionsAsError { get; set; }

	protected AbstractLogger(string moduleName, LogLevel threshold)
	{
		ModuleName = moduleName;
		Threshold = threshold;
	}

	protected abstract void Log(LogLevel level, string message);

	protected abstract void Log(LogLevel level, string message, Exception exception);

	public void Trace(string message)
	{
		if (ShouldLog(LogLevel.Trace))
		{
			Log(LogLevel.Trace, message);
		}
	}

	public void Trace(string message, Exception exception)
	{
		if (ShouldLog(LogLevel.Trace))
		{
			Log(LogLevel.Trace, message, exception);
		}
	}

	public void Info(string message)
	{
		if (ShouldLog(LogLevel.Info))
		{
			Log(LogLevel.Info, message);
		}
	}

	public void Info(string message, Exception exception)
	{
		if (ShouldLog(LogLevel.Info))
		{
			Log(LogLevel.Info, message, exception);
		}
	}

	public void Warn(string message)
	{
		if (ShouldLog(LogLevel.Warn))
		{
			Log(LogLevel.Warn, message);
		}
	}

	public void Warn(string message, Exception exception)
	{
		if (ShouldLog(LogLevel.Warn))
		{
			Log(LogLevel.Warn, message, exception);
		}
	}

	public void Error(string message)
	{
		if (ShouldLog(LogLevel.Error))
		{
			Log(LogLevel.Error, message);
		}
	}

	public void Error(string message, Exception exception)
	{
		if (ShouldLog(LogLevel.Error))
		{
			Log(LogLevel.Error, message, exception);
		}
	}

	private bool ShouldLog(LogLevel level)
	{
		return Threshold <= level;
	}
}
