using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.Logging;

internal class NullLogger : AbstractLogger
{
	internal NullLogger()
		: base("", LogLevel.Trace)
	{
	}

	protected override void Log(LogLevel level, string message)
	{
	}

	protected override void Log(LogLevel level, string message, Exception exception)
	{
	}
}
