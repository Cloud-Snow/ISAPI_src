using System;
using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

internal class ConditionalExecutionScope : ExecutionScope
{
	private ConditionalScopeBase m_scope;

	internal ConditionalExecutionScope(ClientRuntimeContext context, ConditionalScopeBase scope, ExecutionScopeDisposingCallback disposingCallback)
		: base(context, "ConditionalScope", disposingCallback)
	{
		if (scope == null)
		{
			throw new ArgumentNullException("scope");
		}
		m_scope = scope;
	}

	internal override void WriteStart(XmlWriter writer, SerializationContext serializationContext)
	{
		base.WriteStart(writer, serializationContext);
		m_scope.TestExpression.WriteContentAsRawXml(writer);
		serializationContext.MergeFrom(m_scope.TestExpressionSerializationContext);
		if (m_scope.TrueScope == null && m_scope.FalseScope == null)
		{
			writer.WriteStartElement("IfTrueScope");
			writer.WriteAttributeString("Id", ClientRequest.NextSequenceId.ToString(CultureInfo.InvariantCulture));
		}
	}

	internal override void WriteEnd(XmlWriter writer, SerializationContext serializationContext)
	{
		if (m_scope.TrueScope == null && m_scope.FalseScope == null)
		{
			writer.WriteEndElement();
		}
		base.WriteEnd(writer, serializationContext);
	}
}
