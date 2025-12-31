using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client;

public class ServerException : Exception
{
	private string m_serverStackTrace;

	private int m_serverErrorCode;

	private string m_serverErrorValue;

	private string m_serverErrorTypeName;

	private object m_serverErrorDetails;

	private string m_serverErrorTraceCorrelationId;

	public string ServerStackTrace => m_serverStackTrace;

	public int ServerErrorCode => m_serverErrorCode;

	public string ServerErrorValue => m_serverErrorValue;

	public string ServerErrorTypeName => m_serverErrorTypeName;

	public object ServerErrorDetails => m_serverErrorDetails;

	public string ServerErrorTraceCorrelationId => m_serverErrorTraceCorrelationId;

	internal ServerException(string message, string serverStackTrace, int serverErrorCode)
		: this(message, serverStackTrace, serverErrorCode, null, null, null, null)
	{
	}

	internal ServerException(string message, string serverStackTrace, int serverErrorCode, string serverErrorValue, string serverErrorTypeName, object serverErrorDetails, string serverErrorTraceCorrelationId)
		: base(message)
	{
		m_serverStackTrace = serverStackTrace;
		m_serverErrorCode = serverErrorCode;
		m_serverErrorValue = serverErrorValue;
		m_serverErrorTypeName = serverErrorTypeName;
		m_serverErrorDetails = serverErrorDetails;
		m_serverErrorTraceCorrelationId = serverErrorTraceCorrelationId;
	}

	public override string ToString()
	{
		if (string.IsNullOrEmpty(ServerStackTrace))
		{
			return base.ToString();
		}
		return Message + Environment.NewLine + ServerStackTrace;
	}

	internal static ServerException CreateFromErrorInfo(Dictionary<string, object> errorInfo)
	{
		object value;
		string message = ((!errorInfo.TryGetValue("ErrorMessage", out value)) ? string.Empty : ((string)value));
		string serverStackTrace = ((!errorInfo.TryGetValue("ErrorStackTrace", out value)) ? string.Empty : ((string)value));
		int num = 0;
		if (errorInfo.TryGetValue("ErrorCode", out value))
		{
			if (value is int)
			{
				num = (int)value;
			}
			else if (value is long)
			{
				num = (int)(long)value;
			}
		}
		string serverErrorValue = null;
		if (errorInfo.TryGetValue("ErrorValue", out value))
		{
			serverErrorValue = (string)value;
		}
		string serverErrorTypeName = null;
		if (errorInfo.TryGetValue("ErrorTypeName", out value))
		{
			serverErrorTypeName = (string)value;
		}
		object serverErrorDetails = null;
		if (errorInfo.TryGetValue("ErrorDetails", out value))
		{
			serverErrorDetails = value;
		}
		string serverErrorTraceCorrelationId = null;
		if (errorInfo.TryGetValue("TraceCorrelationId", out value))
		{
			serverErrorTraceCorrelationId = (string)value;
		}
		if (num == -2147024891)
		{
			return new ServerUnauthorizedAccessException(message, serverStackTrace, num, serverErrorValue, serverErrorTypeName, serverErrorDetails, serverErrorTraceCorrelationId);
		}
		return new ServerException(message, serverStackTrace, num, serverErrorValue, serverErrorTypeName, serverErrorDetails, serverErrorTraceCorrelationId);
	}
}
