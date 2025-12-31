using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client;

public abstract class ConditionalScopeBase : IFromJson
{
	private ClientRuntimeContext m_context;

	private bool? m_testResult;

	private ChunkStringBuilder m_testSb;

	private SerializationContext m_testSerializationContext;

	private bool m_allowAllActions;

	private ExecutionScope m_trueScope;

	private ExecutionScope m_falseScope;

	private ExecutionScope m_scope;

	internal ChunkStringBuilder TestExpression => m_testSb;

	internal SerializationContext TestExpressionSerializationContext => m_testSerializationContext;

	internal ExecutionScope TrueScope => m_trueScope;

	internal ExecutionScope FalseScope => m_falseScope;

	public bool? TestResult => m_testResult;

	protected ConditionalScopeBase(ClientRuntimeContext context, bool allowAllActions)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		m_context = context;
		m_allowAllActions = allowAllActions;
	}

	internal abstract ChunkStringBuilder BuildConditionExpression(SerializationContext serializationContext);

	public IDisposable StartScope()
	{
		if (m_scope != null)
		{
			throw CreateInvalidUsageException();
		}
		m_testSerializationContext = new SerializationContext(m_context);
		m_testSb = BuildConditionExpression(m_testSerializationContext);
		m_scope = new ConditionalExecutionScope(m_context, this, OnScopeDisposing);
		m_context.AddQueryIdAndResultObject(m_scope.Id, this);
		return m_scope;
	}

	private void OnScopeDisposing()
	{
		if (m_trueScope != null && !m_trueScope.Disposed)
		{
			throw CreateInvalidUsageException();
		}
		if (m_falseScope != null && !m_falseScope.Disposed)
		{
			throw CreateInvalidUsageException();
		}
		if (m_trueScope != null || m_falseScope != null)
		{
			if (!(m_context.PendingRequest.LastAction is ClientActionExecutionScopeEnd clientActionExecutionScopeEnd))
			{
				throw CreateInvalidUsageException();
			}
			if (clientActionExecutionScopeEnd.Scope.Name != "IfTrueScope" && clientActionExecutionScopeEnd.Scope.Name != "IfFalseScope")
			{
				throw CreateInvalidUsageException();
			}
		}
		if (m_allowAllActions)
		{
			return;
		}
		int count = m_context.PendingRequest.Actions.Count;
		for (int num = count - 1; num >= 0; num--)
		{
			ClientAction clientAction = m_context.PendingRequest.Actions[num];
			if (object.ReferenceEquals(clientAction, m_scope.ClientActionExecutionScopeStart))
			{
				break;
			}
			bool flag = false;
			if (clientAction is ClientQueryInternal || clientAction is ClientActionExecutionScopeStart || clientAction is ClientActionExecutionScopeEnd || clientAction is ObjectIdentityQuery)
			{
				flag = true;
			}
			if (!flag && clientAction is ClientActionInstantiateObjectPath clientActionInstantiateObjectPath && (clientActionInstantiateObjectPath.Path is ObjectPathConstructor || clientActionInstantiateObjectPath.Path is ObjectPathIdentity || clientActionInstantiateObjectPath.Path is ObjectPathProperty || clientActionInstantiateObjectPath.Path is ObjectPathStaticProperty))
			{
				flag = true;
			}
			if (!flag)
			{
				throw new ClientRequestException(Resources.GetString("InvalidUsageOfConditionalScopeNowAllowedAction"));
			}
		}
	}

	public IDisposable StartIfTrue()
	{
		if (m_scope == null || m_scope.Disposed || m_trueScope != null)
		{
			throw CreateInvalidUsageException();
		}
		ClientAction lastAction = m_context.PendingRequest.LastAction;
		if (lastAction == null)
		{
			throw CreateInvalidUsageException();
		}
		if ((lastAction is ClientActionExecutionScopeStart && ((ClientActionExecutionScopeStart)lastAction).Scope.Name == "ConditionalScope") || (lastAction is ClientActionExecutionScopeEnd && ((ClientActionExecutionScopeEnd)lastAction).Scope.Name == "IfFalseScope"))
		{
			m_trueScope = new ExecutionScope(m_context, "IfTrueScope", null);
			return m_trueScope;
		}
		throw CreateInvalidUsageException();
	}

	public IDisposable StartIfFalse()
	{
		if (m_scope == null || m_scope.Disposed || m_falseScope != null)
		{
			throw CreateInvalidUsageException();
		}
		ClientAction lastAction = m_context.PendingRequest.LastAction;
		if (lastAction == null)
		{
			throw CreateInvalidUsageException();
		}
		if ((lastAction is ClientActionExecutionScopeStart && ((ClientActionExecutionScopeStart)lastAction).Scope.Name == "ConditionalScope") || (lastAction is ClientActionExecutionScopeEnd && ((ClientActionExecutionScopeEnd)lastAction).Scope.Name == "IfTrueScope"))
		{
			m_falseScope = new ExecutionScope(m_context, "IfFalseScope", null);
			return m_falseScope;
		}
		throw CreateInvalidUsageException();
	}

	internal static Exception CreateInvalidUsageException()
	{
		return new ClientRequestException(Resources.GetString("InvalidUsageOfConditionalScope"));
	}

	public void FromJson(JsonReader reader)
	{
		object obj = reader.ReadObject();
		if (!(obj is Dictionary<string, object> dictionary))
		{
			throw new ClientRequestException(Resources.GetString("UnknownResponseData"));
		}
		if (dictionary.TryGetValue("Test", out var value))
		{
			m_testResult = (bool)value;
		}
	}

	public bool CustomFromJson(JsonReader reader)
	{
		return false;
	}
}
