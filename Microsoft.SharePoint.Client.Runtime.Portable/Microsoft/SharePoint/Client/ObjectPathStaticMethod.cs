using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public class ObjectPathStaticMethod : ObjectPath
{
	private string m_typeId;

	private string m_methodName;

	private object[] m_parameters;

	private SerializationContext m_serializationContext;

	private ChunkStringBuilder m_sb;

	internal override string ObjectName => Resources.GetString("ObjectNameMethod", m_methodName);

	public ObjectPathStaticMethod(ClientRuntimeContext context, string typeId, string methodName, object[] parameters)
		: base(context, null, addToContext: true)
	{
		ClientAction.CheckActionParametersInContext(context, parameters);
		m_typeId = typeId;
		m_methodName = methodName;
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
		writer.WriteAttributeString("Id", base.Id.ToString(CultureInfo.InvariantCulture));
		writer.WriteAttributeString("Name", m_methodName);
		writer.WriteAttributeString("TypeId", m_typeId);
		if (m_parameters != null && m_parameters.Length > 0)
		{
			writer.WriteStartElement("Parameters");
			object[] parameters = m_parameters;
			foreach (object objValue in parameters)
			{
				writer.WriteStartElement("Parameter");
				DataConvert.WriteValueToXmlElement(writer, objValue, serializationContext);
				writer.WriteEndElement();
			}
			writer.WriteEndElement();
		}
		writer.WriteEndElement();
	}

	internal override void Invalidate()
	{
		m_parameters = null;
		m_sb = null;
		m_serializationContext = null;
		base.IsValid = false;
	}
}
