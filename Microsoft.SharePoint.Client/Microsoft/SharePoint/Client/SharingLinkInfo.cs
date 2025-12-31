using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.SharingLinkInfo", ValueObject = true, ServerTypeId = "{43647532-53c0-489a-a800-b51f5a3804a2}")]
public class SharingLinkInfo : ClientValueObject
{
	private bool m_isActive;

	private SharingLinkKind m_linkKind;

	private string m_url;

	[Remote]
	public bool IsActive => m_isActive;

	[Remote]
	public SharingLinkKind LinkKind => m_linkKind;

	[Remote]
	public string Url => m_url;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{43647532-53c0-489a-a800-b51f5a3804a2}";

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
		if (writer == null)
		{
			throw new ArgumentNullException("writer");
		}
		if (serializationContext == null)
		{
			throw new ArgumentNullException("serializationContext");
		}
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsActive");
		DataConvert.WriteValueToXmlElement(writer, IsActive, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LinkKind");
		DataConvert.WriteValueToXmlElement(writer, LinkKind, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Url");
		DataConvert.WriteValueToXmlElement(writer, Url, serializationContext);
		writer.WriteEndElement();
		base.WriteToXml(writer, serializationContext);
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "IsActive":
			flag = true;
			reader.ReadName();
			m_isActive = reader.ReadBoolean();
			break;
		case "LinkKind":
			flag = true;
			reader.ReadName();
			m_linkKind = reader.ReadEnum<SharingLinkKind>();
			break;
		case "Url":
			flag = true;
			reader.ReadName();
			m_url = reader.ReadString();
			break;
		}
		return flag;
	}
}
