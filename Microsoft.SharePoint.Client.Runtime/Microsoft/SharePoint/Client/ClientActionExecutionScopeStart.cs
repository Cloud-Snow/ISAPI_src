using System.Xml;

namespace Microsoft.SharePoint.Client;

internal sealed class ClientActionExecutionScopeStart : ClientAction
{
	private ExecutionScope m_scope;

	public ExecutionScope Scope => m_scope;

	public ClientActionExecutionScopeStart(ExecutionScope scope, string name)
		: base(null, name)
	{
		m_scope = scope;
	}

	internal override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
	}
}
