using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public class ObjectPathMethod : ObjectPath
{
	private string m_methodName;

	private SerializationContext m_serializationContext;

	private ChunkStringBuilder m_sb;

	private object[] m_parameters;

	internal override string ObjectName => Resources.GetString("ObjectNameMethod", m_methodName);

	public ObjectPathMethod(ClientRuntimeContext context, ObjectPath parent, string methodName, object[] parameters)
		: base(context, parent, addToContext: true)
	{
		ClientAction.CheckActionParametersInContext(context, parameters);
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
		writer.WriteStartElement("Method");
		writer.WriteAttributeString("Id", base.Id.ToString(CultureInfo.InvariantCulture));
		writer.WriteAttributeString("ParentId", base.Parent.Id.ToString(CultureInfo.InvariantCulture));
		serializationContext.AddObjectPath(base.Parent);
		writer.WriteAttributeString("Name", m_methodName);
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
