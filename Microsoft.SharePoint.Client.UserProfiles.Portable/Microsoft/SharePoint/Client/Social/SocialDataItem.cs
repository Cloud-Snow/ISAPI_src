using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialDataItem", ValueObject = true, ServerTypeId = "{f6aef1d2-6189-4848-9f6c-c4cccf4d548d}")]
public class SocialDataItem : ClientValueObject
{
	private string m_accountName;

	private SocialDataItemType m_itemType;

	private Guid m_tagGuid;

	private string m_text;

	private string m_uri;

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
	public SocialDataItemType ItemType
	{
		get
		{
			return m_itemType;
		}
		set
		{
			m_itemType = value;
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

	[Remote]
	public string Text
	{
		get
		{
			return m_text;
		}
		set
		{
			m_text = value;
		}
	}

	[Remote]
	public string Uri
	{
		get
		{
			return m_uri;
		}
		set
		{
			m_uri = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{f6aef1d2-6189-4848-9f6c-c4cccf4d548d}";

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
		writer.WriteAttributeString("Name", "ItemType");
		DataConvert.WriteValueToXmlElement(writer, ItemType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TagGuid");
		DataConvert.WriteValueToXmlElement(writer, TagGuid, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Text");
		DataConvert.WriteValueToXmlElement(writer, Text, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Uri");
		DataConvert.WriteValueToXmlElement(writer, Uri, serializationContext);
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
		case "ItemType":
			flag = true;
			reader.ReadName();
			m_itemType = reader.ReadEnum<SocialDataItemType>();
			break;
		case "TagGuid":
			flag = true;
			reader.ReadName();
			m_tagGuid = reader.ReadGuid();
			break;
		case "Text":
			flag = true;
			reader.ReadName();
			m_text = reader.ReadString();
			break;
		case "Uri":
			flag = true;
			reader.ReadName();
			m_uri = reader.ReadString();
			break;
		}
		return flag;
	}
}
