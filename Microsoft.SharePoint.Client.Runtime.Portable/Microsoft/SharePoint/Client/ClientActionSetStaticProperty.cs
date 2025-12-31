using System;
using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public sealed class ClientActionSetStaticProperty : ClientAction
{
	private string m_typeId;

	private object m_propValue;

	private SerializationContext m_serializationContext;

	private ChunkStringBuilder m_sb;

	public ClientActionSetStaticProperty(ClientRuntimeContext context, string typeId, string propName, object propValue)
		: base(null, propName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction.CheckActionParameterInContext(context, propValue);
		m_typeId = typeId;
		m_propValue = propValue;
		m_serializationContext = new SerializationContext(context);
		m_sb = new ChunkStringBuilder();
		XmlWriter xmlWriter = m_sb.CreateXmlWriter();
		WriteToXmlPrivate(xmlWriter, m_serializationContext);
		xmlWriter.Dispose();
		m_propValue = null;
	}

	internal override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
		m_sb.WriteContentAsRawXml(writer);
		serializationContext.MergeFrom(m_serializationContext);
	}

	private void WriteToXmlPrivate(XmlWriter writer, SerializationContext serializationContext)
	{
		writer.WriteStartElement("SetStaticProperty");
		writer.WriteAttributeString("Id", base.Id.ToString(CultureInfo.InvariantCulture));
		writer.WriteAttributeString("TypeId", m_typeId);
		writer.WriteAttributeString("Name", base.Name);
		writer.WriteStartElement("Parameter");
		DataConvert.WriteValueToXmlElement(writer, m_propValue, serializationContext);
		writer.WriteEndElement();
		writer.WriteEndElement();
	}
}
