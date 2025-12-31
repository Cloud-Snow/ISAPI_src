using System;
using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public sealed class ClientActionSetProperty : ClientAction
{
	private string m_propName;

	private object m_propValue;

	private SerializationContext m_serializationContext;

	private ChunkStringBuilder m_sb;

	public ClientActionSetProperty(ClientObject obj, string propName, object propValue)
		: base(obj?.Path, propName)
	{
		if (obj == null)
		{
			throw new ArgumentNullException("obj");
		}
		if (obj.Path == null || !obj.Path.IsValid)
		{
			throw new ClientRequestException(Resources.GetString("NoObjectPathAssociatedWithObject"));
		}
		ClientAction.CheckActionParameterInContext(obj.Context, propValue);
		m_propName = propName;
		m_propValue = propValue;
		m_serializationContext = new SerializationContext(obj.Context);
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
		writer.WriteStartElement("SetProperty");
		writer.WriteAttributeString("Id", base.Id.ToString(CultureInfo.InvariantCulture));
		writer.WriteAttributeString("ObjectPathId", base.Path.Id.ToString(CultureInfo.InvariantCulture));
		writer.WriteAttributeString("Name", m_propName);
		serializationContext.AddObjectPath(base.Path);
		writer.WriteStartElement("Parameter");
		DataConvert.WriteValueToXmlElement(writer, m_propValue, serializationContext);
		writer.WriteEndElement();
		writer.WriteEndElement();
	}
}
