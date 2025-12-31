using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialActorInfo", ValueObject = true, ServerTypeId = "{700a3260-5afb-4cf9-b401-a8e1f2c89efc}")]
public class SocialActorInfo : ClientValueObject
{
	private string m_accountName;

	private SocialActorType m_actorType;

	private string m_contentUri;

	private string m_id;

	private Guid m_tagGuid;

	[Remote]
	public string AccountName
	{
		get
		{
			return m_accountName;
		}
		set
		{
			m_accountName = value;
		}
	}

	[Remote]
	public SocialActorType ActorType
	{
		get
		{
			return m_actorType;
		}
		set
		{
			m_actorType = value;
		}
	}

	[Remote]
	public string ContentUri
	{
		get
		{
			return m_contentUri;
		}
		set
		{
			m_contentUri = value;
		}
	}

	[Remote]
	public string Id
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
	public Guid TagGuid
	{
		get
		{
			return m_tagGuid;
		}
		set
		{
			m_tagGuid = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{700a3260-5afb-4cf9-b401-a8e1f2c89efc}";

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
		writer.WriteAttributeString("Name", "AccountName");
		DataConvert.WriteValueToXmlElement(writer, AccountName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ActorType");
		DataConvert.WriteValueToXmlElement(writer, ActorType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ContentUri");
		DataConvert.WriteValueToXmlElement(writer, ContentUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TagGuid");
		DataConvert.WriteValueToXmlElement(writer, TagGuid, serializationContext);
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
		case "AccountName":
			flag = true;
			reader.ReadName();
			m_accountName = reader.ReadString();
			break;
		case "ActorType":
			flag = true;
			reader.ReadName();
			m_actorType = reader.ReadEnum<SocialActorType>();
			break;
		case "ContentUri":
			flag = true;
			reader.ReadName();
			m_contentUri = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			m_id = reader.ReadString();
			break;
		case "TagGuid":
			flag = true;
			reader.ReadName();
			m_tagGuid = reader.ReadGuid();
			break;
		}
		return flag;
	}
}
