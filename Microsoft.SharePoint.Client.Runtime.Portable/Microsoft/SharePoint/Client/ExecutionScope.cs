using System;
using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

internal class ExecutionScope : IDisposable
{
	private ClientRuntimeContext m_context;

	private bool m_disposed;

	private string m_name;

	private long m_id;

	private ExecutionScopeDisposingCallback m_disposingCallback;

	private ClientActionExecutionScopeStart m_clientActionExecutionScopeStart;

	internal ClientActionExecutionScopeStart ClientActionExecutionScopeStart => m_clientActionExecutionScopeStart;

	public long Id => m_id;

	public string Name => m_name;

	internal bool Disposed => m_disposed;

	internal ExecutionScope(ClientRuntimeContext context, string name, ExecutionScopeDisposingCallback disposingCallback)
	{
		m_context = context;
		m_name = name;
		m_id = ClientRequest.NextSequenceId;
		m_context.PendingRequest.ExecutionScopes.Push(this);
		m_clientActionExecutionScopeStart = new ClientActionExecutionScopeStart(this, m_name);
		m_context.PendingRequest.AddQuery(m_clientActionExecutionScopeStart);
		m_disposingCallback = disposingCallback;
	}

	public void Dispose()
	{
		if (m_disposed)
		{
			throw ExceptionHandlingScope.CreateInvalidUsageException();
		}
		if (m_disposingCallback != null)
		{
			m_disposingCallback();
		}
		if (m_context.PendingRequest.ExecutionScopes.Count > 0 && m_context.PendingRequest.ExecutionScopes.Pop() == this)
		{
			m_context.PendingRequest.AddQuery(new ClientActionExecutionScopeEnd(this, m_name));
			m_disposed = true;
			return;
		}
		throw ExceptionHandlingScope.CreateInvalidUsageException();
	}

	internal virtual void WriteStart(XmlWriter writer, SerializationContext serializationContext)
	{
		writer.WriteStartElement(m_name);
		writer.WriteAttributeString("Id", Id.ToString(CultureInfo.InvariantCulture));
	}

	internal virtual void WriteEnd(XmlWriter writer, SerializationContext serializationContext)
	{
		writer.WriteEndElement();
	}
}
