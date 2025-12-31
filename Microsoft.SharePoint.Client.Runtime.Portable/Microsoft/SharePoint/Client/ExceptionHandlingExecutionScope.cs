using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

internal class ExceptionHandlingExecutionScope : ExecutionScope
{
	private ExceptionHandlingScope m_scope;

	internal ExceptionHandlingExecutionScope(ClientRuntimeContext context, ExceptionHandlingScope scope, ExecutionScopeDisposingCallback callback)
		: base(context, "ExceptionHandlingScope", callback)
	{
		m_scope = scope;
	}

	internal override void WriteStart(XmlWriter writer, SerializationContext serializationContext)
	{
		if (m_scope.IsSimpleForm)
		{
			writer.WriteStartElement("ExceptionHandlingScopeSimple");
			writer.WriteAttributeString("Id", base.Id.ToString(CultureInfo.InvariantCulture));
		}
		else
		{
			base.WriteStart(writer, serializationContext);
		}
	}
}
