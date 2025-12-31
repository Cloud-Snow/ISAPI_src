using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Video;

[ScriptType("SP.Video.EmbedCodeConfiguration", ValueObject = true, ServerTypeId = "{294cf1eb-cef4-49e0-b114-648abb3916af}")]
public class EmbedCodeConfiguration : ClientValueObject
{
	private bool m_autoPlay;

	private bool m_displayTitle;

	private bool m_linkToOwnerProfilePage;

	private bool m_linkToVideoHomePage;

	private bool m_loop;

	private uint m_pixelHeight;

	private uint m_pixelWidth;

	private string m_previewImagePath;

	private uint m_startTime;

	[Remote]
	public bool AutoPlay
	{
		get
		{
			return m_autoPlay;
		}
		set
		{
			m_autoPlay = value;
		}
	}

	[Remote]
	public bool DisplayTitle
	{
		get
		{
			return m_displayTitle;
		}
		set
		{
			m_displayTitle = value;
		}
	}

	[Remote]
	public bool LinkToOwnerProfilePage
	{
		get
		{
			return m_linkToOwnerProfilePage;
		}
		set
		{
			m_linkToOwnerProfilePage = value;
		}
	}

	[Remote]
	public bool LinkToVideoHomePage
	{
		get
		{
			return m_linkToVideoHomePage;
		}
		set
		{
			m_linkToVideoHomePage = value;
		}
	}

	[Remote]
	public bool Loop
	{
		get
		{
			return m_loop;
		}
		set
		{
			m_loop = value;
		}
	}

	[Remote]
	public uint PixelHeight
	{
		get
		{
			return m_pixelHeight;
		}
		set
		{
			m_pixelHeight = value;
		}
	}

	[Remote]
	public uint PixelWidth
	{
		get
		{
			return m_pixelWidth;
		}
		set
		{
			m_pixelWidth = value;
		}
	}

	[Remote]
	public string PreviewImagePath
	{
		get
		{
			return m_previewImagePath;
		}
		set
		{
			m_previewImagePath = value;
		}
	}

	[Remote]
	public uint StartTime
	{
		get
		{
			return m_startTime;
		}
		set
		{
			m_startTime = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{294cf1eb-cef4-49e0-b114-648abb3916af}";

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
		writer.WriteAttributeString("Name", "AutoPlay");
		DataConvert.WriteValueToXmlElement(writer, AutoPlay, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DisplayTitle");
		DataConvert.WriteValueToXmlElement(writer, DisplayTitle, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LinkToOwnerProfilePage");
		DataConvert.WriteValueToXmlElement(writer, LinkToOwnerProfilePage, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LinkToVideoHomePage");
		DataConvert.WriteValueToXmlElement(writer, LinkToVideoHomePage, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Loop");
		DataConvert.WriteValueToXmlElement(writer, Loop, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PixelHeight");
		DataConvert.WriteValueToXmlElement(writer, PixelHeight, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PixelWidth");
		DataConvert.WriteValueToXmlElement(writer, PixelWidth, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PreviewImagePath");
		DataConvert.WriteValueToXmlElement(writer, PreviewImagePath, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "StartTime");
		DataConvert.WriteValueToXmlElement(writer, StartTime, serializationContext);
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
		case "AutoPlay":
			flag = true;
			reader.ReadName();
			m_autoPlay = reader.ReadBoolean();
			break;
		case "DisplayTitle":
			flag = true;
			reader.ReadName();
			m_displayTitle = reader.ReadBoolean();
			break;
		case "LinkToOwnerProfilePage":
			flag = true;
			reader.ReadName();
			m_linkToOwnerProfilePage = reader.ReadBoolean();
			break;
		case "LinkToVideoHomePage":
			flag = true;
			reader.ReadName();
			m_linkToVideoHomePage = reader.ReadBoolean();
			break;
		case "Loop":
			flag = true;
			reader.ReadName();
			m_loop = reader.ReadBoolean();
			break;
		case "PixelHeight":
			flag = true;
			reader.ReadName();
			m_pixelHeight = reader.ReadUInt32();
			break;
		case "PixelWidth":
			flag = true;
			reader.ReadName();
			m_pixelWidth = reader.ReadUInt32();
			break;
		case "PreviewImagePath":
			flag = true;
			reader.ReadName();
			m_previewImagePath = reader.ReadString();
			break;
		case "StartTime":
			flag = true;
			reader.ReadName();
			m_startTime = reader.ReadUInt32();
			break;
		}
		return flag;
	}
}
