using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public class ObjectPathProperty : ObjectPath
{
	private string m_propertyName;

	internal override string ObjectName => Resources.GetString("ObjectNameProperty", m_propertyName);

	public ObjectPathProperty(ClientRuntimeContext context, ObjectPath parent, string propertyName)
		: base(context, parent, addToContext: true)
	{
		m_propertyName = propertyName;
	}

	internal override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Id", base.Id.ToString(CultureInfo.InvariantCulture));
		writer.WriteAttributeString("ParentId", base.Parent.Id.ToString(CultureInfo.InvariantCulture));
		serializationContext.AddObjectPath(base.Parent);
		writer.WriteAttributeString("Name", m_propertyName);
		writer.WriteEndElement();
	}
}
