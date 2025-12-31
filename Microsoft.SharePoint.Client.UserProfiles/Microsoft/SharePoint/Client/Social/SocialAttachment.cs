using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialAttachment", ValueObject = true, ServerTypeId = "{74c3aafe-f743-415a-a839-ee0ab0f340a1}")]
public class SocialAttachment : ClientValueObject
{
	private SocialAttachmentKind m_attachmentKind;

	private SocialAttachmentAction m_clickAction;

	private string m_contentUri;

	private string m_description;

	private uint m_height;

	private uint m_length;

	private string m_name;

	private uint m_previewHeight;

	private string m_previewUri;

	private uint m_previewWidth;

	private string m_uri;

	private uint m_width;

	[Remote]
	public SocialAttachmentKind AttachmentKind
	{
		get
		{
			return m_attachmentKind;
		}
		set
		{
			m_attachmentKind = value;
		}
	}

	[Remote]
	public SocialAttachmentAction ClickAction
	{
		get
		{
			return m_clickAction;
		}
		set
		{
			m_clickAction = value;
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
	public string Description
	{
		get
		{
			return m_description;
		}
		set
		{
			m_description = value;
		}
	}

	[Remote]
	public uint Height
	{
		get
		{
			return m_height;
		}
		set
		{
			m_height = value;
		}
	}

	[Remote]
	public uint Length
	{
		get
		{
			return m_length;
		}
		set
		{
			m_length = value;
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			return m_name;
		}
		set
		{
			m_name = value;
		}
	}

	[Remote]
	public uint PreviewHeight
	{
		get
		{
			return m_previewHeight;
		}
		set
		{
			m_previewHeight = value;
		}
	}

	[Remote]
	public string PreviewUri
	{
		get
		{
			return m_previewUri;
		}
		set
		{
			m_previewUri = value;
		}
	}

	[Remote]
	public uint PreviewWidth
	{
		get
		{
			return m_previewWidth;
		}
		set
		{
			m_previewWidth = value;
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

	[Remote]
	public uint Width
	{
		get
		{
			return m_width;
		}
		set
		{
			m_width = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{74c3aafe-f743-415a-a839-ee0ab0f340a1}";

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
		writer.WriteAttributeString("Name", "AttachmentKind");
		DataConvert.WriteValueToXmlElement(writer, AttachmentKind, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ClickAction");
		DataConvert.WriteValueToXmlElement(writer, ClickAction, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ContentUri");
		DataConvert.WriteValueToXmlElement(writer, ContentUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Description");
		DataConvert.WriteValueToXmlElement(writer, Description, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Height");
		DataConvert.WriteValueToXmlElement(writer, Height, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Length");
		DataConvert.WriteValueToXmlElement(writer, Length, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PreviewHeight");
		DataConvert.WriteValueToXmlElement(writer, PreviewHeight, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PreviewUri");
		DataConvert.WriteValueToXmlElement(writer, PreviewUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PreviewWidth");
		DataConvert.WriteValueToXmlElement(writer, PreviewWidth, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Uri");
		DataConvert.WriteValueToXmlElement(writer, Uri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Width");
		DataConvert.WriteValueToXmlElement(writer, Width, serializationContext);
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
		case "AttachmentKind":
			flag = true;
			reader.ReadName();
			m_attachmentKind = reader.ReadEnum<SocialAttachmentKind>();
			break;
		case "ClickAction":
			flag = true;
			reader.ReadName();
			m_clickAction = reader.Read<SocialAttachmentAction>();
			break;
		case "ContentUri":
			flag = true;
			reader.ReadName();
			m_contentUri = reader.ReadString();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			m_description = reader.ReadString();
			break;
		case "Height":
			flag = true;
			reader.ReadName();
			m_height = reader.ReadUInt32();
			break;
		case "Length":
			flag = true;
			reader.ReadName();
			m_length = reader.ReadUInt32();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		case "PreviewHeight":
			flag = true;
			reader.ReadName();
			m_previewHeight = reader.ReadUInt32();
			break;
		case "PreviewUri":
			flag = true;
			reader.ReadName();
			m_previewUri = reader.ReadString();
			break;
		case "PreviewWidth":
			flag = true;
			reader.ReadName();
			m_previewWidth = reader.ReadUInt32();
			break;
		case "Uri":
			flag = true;
			reader.ReadName();
			m_uri = reader.ReadString();
			break;
		case "Width":
			flag = true;
			reader.ReadName();
			m_width = reader.ReadUInt32();
			break;
		}
		return flag;
	}
}
