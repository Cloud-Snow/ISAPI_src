using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialPost", ValueObject = true, ServerTypeId = "{11386a5f-9543-44b8-8a96-1aa33d964f87}")]
public class SocialPost : ClientValueObject
{
	private SocialAttachment m_attachment;

	private SocialPostAttributes m_attributes;

	private int m_authorIndex;

	private DateTime m_createdTime;

	private string m_id;

	private SocialPostActorInfo m_likerInfo;

	private DateTime m_modifiedTime;

	private SocialDataOverlay[] m_overlays;

	private SocialPostType m_postType;

	private string m_preferredImageUri;

	private SocialLink m_source;

	private string m_text;

	[Remote]
	public SocialAttachment Attachment => m_attachment;

	[Remote]
	public SocialPostAttributes Attributes => m_attributes;

	[Remote]
	public int AuthorIndex => m_authorIndex;

	[Remote]
	public DateTime CreatedTime => m_createdTime;

	[Remote]
	public string Id => m_id;

	[Remote]
	public SocialPostActorInfo LikerInfo => m_likerInfo;

	[Remote]
	public DateTime ModifiedTime => m_modifiedTime;

	[Remote]
	public SocialDataOverlay[] Overlays => m_overlays;

	[Remote]
	public SocialPostType PostType => m_postType;

	[Remote]
	public string PreferredImageUri => m_preferredImageUri;

	[Remote]
	public SocialLink Source => m_source;

	[Remote]
	public string Text => m_text;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{11386a5f-9543-44b8-8a96-1aa33d964f87}";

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
		writer.WriteAttributeString("Name", "Attributes");
		DataConvert.WriteValueToXmlElement(writer, Attributes, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "AuthorIndex");
		DataConvert.WriteValueToXmlElement(writer, AuthorIndex, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CreatedTime");
		DataConvert.WriteValueToXmlElement(writer, CreatedTime, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LikerInfo");
		DataConvert.WriteValueToXmlElement(writer, LikerInfo, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ModifiedTime");
		DataConvert.WriteValueToXmlElement(writer, ModifiedTime, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Overlays");
		DataConvert.WriteValueToXmlElement(writer, Overlays, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PostType");
		DataConvert.WriteValueToXmlElement(writer, PostType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PreferredImageUri");
		DataConvert.WriteValueToXmlElement(writer, PreferredImageUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Source");
		DataConvert.WriteValueToXmlElement(writer, Source, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Text");
		DataConvert.WriteValueToXmlElement(writer, Text, serializationContext);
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
		case "Attributes":
			flag = true;
			reader.ReadName();
			m_attributes = reader.ReadEnum<SocialPostAttributes>();
			break;
		case "AuthorIndex":
			flag = true;
			reader.ReadName();
			m_authorIndex = reader.ReadInt32();
			break;
		case "CreatedTime":
			flag = true;
			reader.ReadName();
			m_createdTime = reader.ReadDateTime();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			m_id = reader.ReadString();
			break;
		case "LikerInfo":
			flag = true;
			reader.ReadName();
			m_likerInfo = reader.Read<SocialPostActorInfo>();
			break;
		case "ModifiedTime":
			flag = true;
			reader.ReadName();
			m_modifiedTime = reader.ReadDateTime();
			break;
		case "Overlays":
			flag = true;
			reader.ReadName();
			m_overlays = reader.ReadArray<SocialDataOverlay>();
			break;
		case "PostType":
			flag = true;
			reader.ReadName();
			m_postType = reader.ReadEnum<SocialPostType>();
			break;
		case "PreferredImageUri":
			flag = true;
			reader.ReadName();
			m_preferredImageUri = reader.ReadString();
			break;
		case "Source":
			flag = true;
			reader.ReadName();
			m_source = reader.Read<SocialLink>();
			break;
		case "Text":
			flag = true;
			reader.ReadName();
			m_text = reader.ReadString();
			break;
		}
		return flag;
	}
}
