using System;
using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public sealed class ClientActionInvokeMethod : ClientAction
{
	private object[] m_parameters;

	private string m_version;

	private SerializationContext m_serializationContext;

	private ChunkStringBuilder m_sb;

	public ClientActionInvokeMethod(ClientObject obj, string methodName, object[] parameters)
		: base(obj?.Path, methodName)
	{
		if (obj == null)
		{
			throw new ArgumentNullException("obj");
		}
		ClientAction.CheckActionParametersInContext(obj.Context, parameters);
		m_parameters = parameters;
		if (obj.Path == null || !obj.Path.IsValid)
		{
			throw new ClientRequestException(Resources.GetString("NoObjectPathAssociatedWithObject"));
		}
		m_version = obj.ObjectData.Version;
		m_serializationContext = new SerializationContext(obj.Context);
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
		writer.WriteStartElement("Method");
		writer.WriteAttributeString("Name", base.Name);
		writer.WriteAttributeString("Id", base.Id.ToString(CultureInfo.InvariantCulture));
		writer.WriteAttributeString("ObjectPathId", base.Path.Id.ToString(CultureInfo.InvariantCulture));
		if (m_version != null)
		{
			writer.WriteAttributeString("Version", m_version);
		}
		serializationContext.AddObjectPath(base.Path);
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
