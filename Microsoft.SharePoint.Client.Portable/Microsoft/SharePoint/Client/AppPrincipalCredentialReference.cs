using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AppPrincipalCredentialReference", ValueObject = true, ServerTypeId = "{aaf308b2-ebdd-4a5b-be65-01bb0ec8c5be}")]
public sealed class AppPrincipalCredentialReference : ClientValueObject
{
	private Guid m_id;

	private string m_nameIdentifier;

	private DateTime m_notAfter;

	private DateTime m_notBefore;

	[Remote]
	public Guid Id
	{
		get
		{
			return m_id;
		}
		set
		{
			m_id = value;
		}
	}

	[Remote]
	public string NameIdentifier
	{
		get
		{
			return m_nameIdentifier;
		}
		set
		{
			m_nameIdentifier = value;
		}
	}

	[Remote]
	public DateTime NotAfter
	{
		get
		{
			return m_notAfter;
		}
		set
		{
			m_notAfter = value;
		}
	}

	[Remote]
	public DateTime NotBefore
	{
		get
		{
			return m_notBefore;
		}
		set
		{
			m_notBefore = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{aaf308b2-ebdd-4a5b-be65-01bb0ec8c5be}";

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
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "NameIdentifier");
		DataConvert.WriteValueToXmlElement(writer, NameIdentifier, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "NotAfter");
		DataConvert.WriteValueToXmlElement(writer, NotAfter, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "NotBefore");
		DataConvert.WriteValueToXmlElement(writer, NotBefore, serializationContext);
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
		case "Id":
			flag = true;
			reader.ReadName();
			m_id = reader.ReadGuid();
			break;
		case "NameIdentifier":
			flag = true;
			reader.ReadName();
			m_nameIdentifier = reader.ReadString();
			break;
		case "NotAfter":
			flag = true;
			reader.ReadName();
			m_notAfter = reader.ReadDateTime();
			break;
		case "NotBefore":
			flag = true;
			reader.ReadName();
			m_notBefore = reader.ReadDateTime();
			break;
		}
		return flag;
	}
}
