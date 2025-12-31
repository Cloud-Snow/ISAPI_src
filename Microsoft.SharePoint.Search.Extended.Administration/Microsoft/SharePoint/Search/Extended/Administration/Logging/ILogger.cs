using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.Logging;

internal interface ILogger
{
	LogLevel Threshold { get; set; }

	bool TraceExceptionsAsError { get; set; }

	void Trace(string message);

	void Trace(string message, Exception exception);

	void Info(string message);

	void Info(string message, Exception exception);

	void Warn(string message);

	void Warn(string message, Exception exception);

	void Error(string message);

	void Error(string message, Exception exception);
}
