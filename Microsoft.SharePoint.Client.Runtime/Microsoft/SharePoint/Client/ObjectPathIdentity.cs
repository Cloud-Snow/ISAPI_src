using System.Globalization;
using System.Xml;

namespace Microsoft.SharePoint.Client;

internal class ObjectPathIdentity : ObjectPath
{
	private string m_identity;

	public string Identity => m_identity;

	internal override string ObjectName => Resources.GetString("ObjectNameIdentity", m_identity);

	public ObjectPathIdentity(ClientRuntimeContext context, string identity)
		: base(context, null, addToContext: false)
	{
		m_identity = identity;
	}

	internal override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
		writer.WriteStartElement("Identity");
		writer.WriteAttributeString("Id", base.Id.ToString(CultureInfo.InvariantCulture));
		writer.WriteAttributeString("Name", m_identity);
		writer.WriteEndElement();
	}
}
