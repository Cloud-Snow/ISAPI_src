using System;
using System.Linq.Expressions;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public sealed class ConditionalScope : ConditionalScopeBase
{
	private Expression<Func<bool>> m_test;

	public ConditionalScope(ClientRuntimeContext context, Expression<Func<bool>> condition)
		: this(context, condition, allowAllActions: false)
	{
	}

	public ConditionalScope(ClientRuntimeContext context, Expression<Func<bool>> condition, bool allowAllActions)
		: base(context, allowAllActions)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (condition == null)
		{
			throw new ArgumentNullException("condition");
		}
		m_test = condition;
	}

	internal override ChunkStringBuilder BuildConditionExpression(SerializationContext testSerializationContext)
	{
		if (m_test == null)
		{
			throw ConditionalScopeBase.CreateInvalidUsageException();
		}
		ChunkStringBuilder chunkStringBuilder = new ChunkStringBuilder();
		XmlWriter xmlWriter = chunkStringBuilder.CreateXmlWriter();
		xmlWriter.WriteStartElement("Test");
		xmlWriter.WriteStartElement("Body");
		Expression body = m_test.Body;
		ConditionalExpressionToXmlConverter conditionalExpressionToXmlConverter = new ConditionalExpressionToXmlConverter(body, xmlWriter, null, testSerializationContext);
		conditionalExpressionToXmlConverter.Convert();
		xmlWriter.WriteEndElement();
		xmlWriter.WriteEndElement();
		xmlWriter.Flush();
		xmlWriter.Dispose();
		m_test = null;
		return chunkStringBuilder;
	}
}
