using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialPostCreationData", ValueObject = true, ServerTypeId = "{2830dd33-271e-4091-a211-e88988e16b03}")]
public class SocialPostCreationData : ClientValueObject
{
	private SocialAttachment m_attachment;

	private SocialDataItem[] m_contentItems;

	private string m_contentText;

	private SocialPostDefinitionData m_definitionData;

	private string[] m_securityUris;

	private SocialLink m_source;

	private bool m_updateStatusText;

	[Remote]
	public SocialAttachment Attachment
	{
		get
		{
			return m_attachment;
		}
		set
		{
			m_attachment = value;
		}
	}

	[Remote]
	public SocialDataItem[] ContentItems
	{
		get
		{
			return m_contentItems;
		}
		set
		{
			m_contentItems = value;
		}
	}

	[Remote]
	public string ContentText
	{
		get
		{
			return m_contentText;
		}
		set
		{
			m_contentText = value;
		}
	}

	[Remote]
	public SocialPostDefinitionData DefinitionData
	{
		get
		{
			return m_definitionData;
		}
		set
		{
			m_definitionData = value;
		}
	}

	[Remote]
	public string[] SecurityUris
	{
		get
		{
			return m_securityUris;
		}
		set
		{
			m_securityUris = value;
		}
	}

	[Remote]
	public SocialLink Source
	{
		get
		{
			return m_source;
		}
		set
		{
			m_source = value;
		}
	}

	[Remote]
	public bool UpdateStatusText
	{
		get
		{
			return m_updateStatusText;
		}
		set
		{
			m_updateStatusText = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{2830dd33-271e-4091-a211-e88988e16b03}";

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
		writer.WriteAttributeString("Name", "Attachment");
		DataConvert.WriteValueToXmlElement(writer, Attachment, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ContentItems");
		DataConvert.WriteValueToXmlElement(writer, ContentItems, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ContentText");
		DataConvert.WriteValueToXmlElement(writer, ContentText, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DefinitionData");
		DataConvert.WriteValueToXmlElement(writer, DefinitionData, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SecurityUris");
		DataConvert.WriteValueToXmlElement(writer, SecurityUris, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Source");
		DataConvert.WriteValueToXmlElement(writer, Source, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "UpdateStatusText");
		DataConvert.WriteValueToXmlElement(writer, UpdateStatusText, serializationContext);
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
		case "Attachment":
			flag = true;
			reader.ReadName();
			m_attachment = reader.Read<SocialAttachment>();
			break;
		case "ContentItems":
			flag = true;
			reader.ReadName();
			m_contentItems = reader.ReadArray<SocialDataItem>();
			break;
		case "ContentText":
			flag = true;
			reader.ReadName();
			m_contentText = reader.ReadString();
			break;
		case "DefinitionData":
			flag = true;
			reader.ReadName();
			m_definitionData = reader.Read<SocialPostDefinitionData>();
			break;
		case "SecurityUris":
			flag = true;
			reader.ReadName();
			m_securityUris = reader.ReadArray<string>();
			break;
		case "Source":
			flag = true;
			reader.ReadName();
			m_source = reader.Read<SocialLink>();
			break;
		case "UpdateStatusText":
			flag = true;
			reader.ReadName();
			m_updateStatusText = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}
