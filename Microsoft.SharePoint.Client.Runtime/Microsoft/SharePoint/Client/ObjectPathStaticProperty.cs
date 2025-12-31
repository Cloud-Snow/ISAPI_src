using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public class ObjectPathStaticProperty : ObjectPath
{
	private string m_propertyName;

	private string m_typeId;

	internal override string ObjectName => Resources.GetString("ObjectNameProperty", m_propertyName);

	public ObjectPathStaticProperty(ClientRuntimeContext context, string typeId, string propertyName)
		: base(context, null, addToContext: true)
	{
		m_typeId = typeId;
		m_propertyName = propertyName;
	}

	internal override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
		writer.WriteStartElement("StaticProperty");
		writer.WriteAttributeString("Id", base.Id.ToString(CultureInfo.InvariantCulture));
		writer.WriteAttributeString("TypeId", m_typeId);
		writer.WriteAttributeString("Name", m_propertyName);
		writer.WriteEndElement();
	}
}
