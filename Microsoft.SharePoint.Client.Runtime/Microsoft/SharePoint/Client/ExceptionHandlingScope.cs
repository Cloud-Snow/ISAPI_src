using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client;

public sealed class ExceptionHandlingScope : IFromJson
{
	private ClientRuntimeContext m_context;

	private bool m_processed;

	private bool m_hasError;

	private string m_errorMessage;

	private string m_serverStackTrace;

	private int m_serverErrorCode;

	private string m_serverErrorValue;

	private string m_serverErrorTypeName;

	private object m_serverErrorDetails;

	private ExecutionScope m_executionScope;

	private ExecutionScope m_tryScope;

	private ExecutionScope m_catchScope;

	private ExecutionScope m_finallyScope;

	internal bool IsSimpleForm
	{
		get
		{
			if (m_tryScope == null)
			{
				return true;
			}
			return false;
		}
	}

	public bool Processed => m_processed;

	public bool HasException => m_hasError;

	public string ErrorMessage => m_errorMessage;

	public string ServerStackTrace => m_serverStackTrace;

	public int ServerErrorCode => m_serverErrorCode;

	public string ServerErrorValue => m_serverErrorValue;

	public string ServerErrorTypeName => m_serverErrorTypeName;

	public object ServerErrorDetails => m_serverErrorDetails;

	public ExceptionHandlingScope(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		m_context = context;
		m_serverErrorCode = -1;
	}

	internal static Exception CreateInvalidUsageException()
	{
		return new ClientRequestException(Resources.GetString("InvalidUsageOfExceptionHandlingScope"));
	}

	public IDisposable StartScope()
	{
		if (m_executionScope != null)
		{
			throw CreateInvalidUsageException();
		}
		m_executionScope = new ExceptionHandlingExecutionScope(m_context, this, ExceptionHandlingScopeDisposingCallback);
		m_context.PendingRequest.AddQueryIdAndResultObject(m_executionScope.Id, this);
		return m_executionScope;
	}

	private void ExceptionHandlingScopeDisposingCallback()
	{
		if (m_tryScope != null)
		{
			if (m_catchScope == null && m_finallyScope == null)
			{
				throw CreateInvalidUsageException();
			}
			ClientAction lastAction = m_context.PendingRequest.LastAction;
			if (lastAction == null || !(lastAction is ClientActionExecutionScopeEnd))
			{
				throw CreateInvalidUsageException();
			}
			ClientActionExecutionScopeEnd clientActionExecutionScopeEnd = (ClientActionExecutionScopeEnd)lastAction;
			if (clientActionExecutionScopeEnd.Scope.Name != "CatchScope" && clientActionExecutionScopeEnd.Scope.Name != "FinallyScope")
			{
				throw CreateInvalidUsageException();
			}
		}
	}

	public IDisposable StartTry()
	{
		if (m_executionScope == null || m_executionScope.Disposed || m_tryScope != null)
		{
			throw CreateInvalidUsageException();
		}
		ClientAction lastAction = m_context.PendingRequest.LastAction;
		if (lastAction == null || !(lastAction is ClientActionExecutionScopeStart))
		{
			throw CreateInvalidUsageException();
		}
		if (((ClientActionExecutionScopeStart)lastAction).Scope.Name != "ExceptionHandlingScope")
		{
			throw CreateInvalidUsageException();
		}
		m_tryScope = new ExecutionScope(m_context, "TryScope", null);
		return m_tryScope;
	}

	public IDisposable StartCatch()
	{
		if (m_executionScope == null || m_executionScope.Disposed || m_tryScope == null || !m_tryScope.Disposed || m_catchScope != null || m_finallyScope != null)
		{
			throw CreateInvalidUsageException();
		}
		ClientAction lastAction = m_context.PendingRequest.LastAction;
		if (lastAction == null || !(lastAction is ClientActionExecutionScopeEnd))
		{
			throw CreateInvalidUsageException();
		}
		if (((ClientActionExecutionScopeEnd)lastAction).Scope.Name != "TryScope")
		{
			throw CreateInvalidUsageException();
		}
		m_catchScope = new ExecutionScope(m_context, "CatchScope", null);
		return m_catchScope;
	}

	public IDisposable StartFinally()
	{
		if (m_executionScope == null || m_executionScope.Disposed || m_tryScope == null || !m_tryScope.Disposed || (m_catchScope != null && !m_catchScope.Disposed) || m_finallyScope != null)
		{
			throw CreateInvalidUsageException();
		}
		ClientAction lastAction = m_context.PendingRequest.LastAction;
		if (lastAction == null || !(lastAction is ClientActionExecutionScopeEnd))
		{
			throw CreateInvalidUsageException();
		}
		if (((ClientActionExecutionScopeEnd)lastAction).Scope.Name != "TryScope" && ((ClientActionExecutionScopeEnd)lastAction).Scope.Name != "CatchScope")
		{
			throw CreateInvalidUsageException();
		}
		m_finallyScope = new ExecutionScope(m_context, "FinallyScope", null);
		return m_finallyScope;
	}

	void IFromJson.FromJson(JsonReader reader)
	{
		object value = reader.ReadObject();
		if (!(value is Dictionary<string, object> dictionary))
		{
			throw new ClientRequestException(Resources.GetString("UnknownResponseData"));
		}
		if (dictionary.TryGetValue("HasException", out value))
		{
			m_hasError = (bool)value;
			if (m_hasError)
			{
				if (!dictionary.TryGetValue("ErrorInfo", out value))
				{
					throw new ClientRequestException(Resources.GetString("UnknownResponseData"));
				}
				if (!(value is Dictionary<string, object> errorInfo))
				{
					throw new ClientRequestException(Resources.GetString("UnknownResponseData"));
				}
				ServerException ex = ServerException.CreateFromErrorInfo(errorInfo);
				m_errorMessage = ex.Message;
				m_serverStackTrace = ex.ServerStackTrace;
				m_serverErrorCode = ex.ServerErrorCode;
				m_serverErrorValue = ex.ServerErrorValue;
				m_serverErrorTypeName = ex.ServerErrorTypeName;
				m_serverErrorDetails = ex.ServerErrorDetails;
			}
			m_processed = true;
			return;
		}
		throw new ClientRequestException(Resources.GetString("UnknownResponseData"));
	}

	bool IFromJson.CustomFromJson(JsonReader reader)
	{
		return false;
	}
}
