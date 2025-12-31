using System;
using System.Text;

namespace Microsoft.SharePoint.Search.Extended.Administration.Logging;

internal class ConsoleLogger : AbstractLogger
{
	public ConsoleLogger(string moduleName, LogLevel threshold)
		: base(moduleName, threshold)
	{
	}

	protected override void Log(LogLevel level, string message)
	{
		LogInternal(level, message);
	}

	protected override void Log(LogLevel level, string message, Exception exception)
	{
		LogInternal(level, IncludeException(message, exception));
	}

	private void LogInternal(LogLevel level, string message)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("[").Append(Microsoft.SharePoint.Search.Extended.Administration.Logging.Log.GetLocalTimestamp()).Append("] ");
		stringBuilder.Append(base.ModuleName).Append(" [");
		switch (level)
		{
		case LogLevel.Trace:
			stringBuilder.Append("TRACE");
			break;
		case LogLevel.Info:
			stringBuilder.Append("INFO");
			break;
		case LogLevel.Warn:
			stringBuilder.Append("WARN");
			break;
		case LogLevel.Error:
			stringBuilder.Append("ERROR");
			break;
		default:
			stringBuilder.Append("UNKNOWN");
			break;
		}
		stringBuilder.Append("]: ").Append(message);
		Console.Error.WriteLine(stringBuilder.ToString());
	}

	private static string IncludeException(string message, Exception exception)
	{
		return message + " Exception: " + exception.ToString().Replace('\n', ' ').Replace('\r', ' ');
	}
}
