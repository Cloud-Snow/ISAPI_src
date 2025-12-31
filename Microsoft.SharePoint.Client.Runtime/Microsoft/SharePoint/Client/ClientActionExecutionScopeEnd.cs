using System.Xml;

namespace Microsoft.SharePoint.Client;

internal sealed class ClientActionExecutionScopeEnd : ClientAction
{
	private ExecutionScope m_scope;

	public ExecutionScope Scope => m_scope;

	public ClientActionExecutionScopeEnd(ExecutionScope scope, string name)
		: base(null, name)
	{
		m_scope = scope;
	}

	internal override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
	}
}
