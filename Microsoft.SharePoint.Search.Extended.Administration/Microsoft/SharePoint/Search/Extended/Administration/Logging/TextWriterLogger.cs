using System;
using System.IO;
using System.Text;

namespace Microsoft.SharePoint.Search.Extended.Administration.Logging;

internal class TextWriterLogger : AbstractLogger
{
	private readonly TextWriter _writer;

	public TextWriterLogger(TextWriter writer, LogLevel level)
		: base("AdminService", level)
	{
		if (writer == null)
		{
			throw new ArgumentNullException("The text writer to log to cannot be null");
		}
		_writer = writer;
	}

	protected override void Log(LogLevel level, string message)
	{
		WriteLogEntry(level, message, null);
	}

	protected override void Log(LogLevel level, string message, Exception exception)
	{
		WriteLogEntry(level, message, exception);
	}

	private void WriteLogEntry(LogLevel level, string message, Exception exception)
	{
		lock (_writer)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("[").Append(Microsoft.SharePoint.Search.Extended.Administration.Logging.Log.GetLocalTimestamp()).Append("] ");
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
			stringBuilder.Append(": ").Append(message);
			if (exception != null)
			{
				stringBuilder.AppendLine();
				stringBuilder.Append(exception);
			}
			_writer.WriteLine(stringBuilder.ToString());
			_writer.Flush();
		}
	}
}
