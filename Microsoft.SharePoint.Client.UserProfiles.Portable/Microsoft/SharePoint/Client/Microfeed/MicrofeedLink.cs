using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedLink", ValueObject = true, ServerTypeId = "{c02ef750-4f26-45a6-a8b5-58f391c6c490}")]
public class MicrofeedLink : ClientValueObject
{
	private MicrofeedLinkAction m_clickAction;

	private string m_contentUri;

	private string m_description;

	private uint m_height;

	private string m_href;

	private uint m_length;

	private MicrofeedLinkType m_linkType;

	private string m_name;

	private uint m_previewHeight;

	private string m_previewPictureUrl;

	private uint m_previewWidth;

	private MicrofeedStatusCode m_status;

	private uint m_width;

	[Remote]
	public MicrofeedLinkAction ClickAction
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
	public string Href
	{
		get
		{
			return m_href;
		}
		set
		{
			m_href = value;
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
	public MicrofeedLinkType LinkType
	{
		get
		{
			return m_linkType;
		}
		set
		{
			m_linkType = value;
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
	public string PreviewPictureUrl
	{
		get
		{
			return m_previewPictureUrl;
		}
		set
		{
			m_previewPictureUrl = value;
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
	public MicrofeedStatusCode Status => m_status;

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
	public override string TypeId => "{c02ef750-4f26-45a6-a8b5-58f391c6c490}";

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
		writer.WriteAttributeString("Name", "Href");
		DataConvert.WriteValueToXmlElement(writer, Href, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Length");
		DataConvert.WriteValueToXmlElement(writer, Length, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LinkType");
		DataConvert.WriteValueToXmlElement(writer, LinkType, serializationContext);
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
		writer.WriteAttributeString("Name", "PreviewPictureUrl");
		DataConvert.WriteValueToXmlElement(writer, PreviewPictureUrl, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PreviewWidth");
		DataConvert.WriteValueToXmlElement(writer, PreviewWidth, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Status");
		DataConvert.WriteValueToXmlElement(writer, Status, serializationContext);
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
		case "ClickAction":
			flag = true;
			reader.ReadName();
			m_clickAction = reader.Read<MicrofeedLinkAction>();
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
		case "Href":
			flag = true;
			reader.ReadName();
			m_href = reader.ReadString();
			break;
		case "Length":
			flag = true;
			reader.ReadName();
			m_length = reader.ReadUInt32();
			break;
		case "LinkType":
			flag = true;
			reader.ReadName();
			m_linkType = reader.ReadEnum<MicrofeedLinkType>();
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
		case "PreviewPictureUrl":
			flag = true;
			reader.ReadName();
			m_previewPictureUrl = reader.ReadString();
			break;
		case "PreviewWidth":
			flag = true;
			reader.ReadName();
			m_previewWidth = reader.ReadUInt32();
			break;
		case "Status":
			flag = true;
			reader.ReadName();
			m_status = reader.ReadEnum<MicrofeedStatusCode>();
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
