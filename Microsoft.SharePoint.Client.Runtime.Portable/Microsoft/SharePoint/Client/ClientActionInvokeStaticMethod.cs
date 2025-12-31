using System;
using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public sealed class ClientActionInvokeStaticMethod : ClientAction
{
	private object[] m_parameters;

	private string m_typeId;

	private SerializationContext m_serializationContext;

	private ChunkStringBuilder m_sb;

	public ClientActionInvokeStaticMethod(ClientRuntimeContext context, string typeId, string methodName, object[] parameters)
		: base(null, methodName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction.CheckActionParametersInContext(context, parameters);
		m_typeId = typeId;
		m_parameters = parameters;
		m_serializationContext = new SerializationContext(context);
		m_sb = new ChunkStringBuilder();
		XmlWriter xmlWriter = m_sb.CreateXmlWriter();
		WriteToXmlPrivate(xmlWriter, m_serializationContext);
		xmlWriter.Dispose();
		m_parameters = null;
	}

	internal override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
		m_sb.WriteContentAsRawXml(writer);
		serializationContext.MergeFrom(m_serializationContext);
	}

	private void WriteToXmlPrivate(XmlWriter writer, SerializationContext serializationContext)
	{
		writer.WriteStartElement("StaticMethod");
		writer.WriteAttributeString("TypeId", m_typeId);
		writer.WriteAttributeString("Name", base.Name);
		writer.WriteAttributeString("Id", base.Id.ToString(CultureInfo.InvariantCulture));
		if (m_parameters != null && m_parameters.Length > 0)
		{
			writer.WriteStartElement("Parameters");
			for (int i = 0; i < m_parameters.Length; i++)
			{
				object objValue = m_parameters[i];
				writer.WriteStartElement("Parameter");
				DataConvert.WriteValueToXmlElement(writer, objValue, serializationContext);
				writer.WriteEndElement();
			}
			writer.WriteEndElement();
		}
		writer.WriteEndElement();
	}
}
