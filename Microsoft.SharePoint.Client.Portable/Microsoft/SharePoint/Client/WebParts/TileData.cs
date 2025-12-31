using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.WebParts;

[ScriptType("SP.WebParts.TileData", ValueObject = true, ServerTypeId = "{9786d53b-4147-4e57-9d94-1d9f335d42b3}")]
public sealed class TileData : ClientValueObject
{
	private IEnumerable<string> m_backgroundCollageImageLocations;

	private string m_backgroundImageLocation;

	private bool m_backgroundImageRendersAsIcon;

	private string m_bodyText;

	private string m_description;

	private bool m_hoverDisabled;

	private int m_iD;

	private bool m_isWide;

	private string m_linkLocation;

	private int m_tileOrder;

	private string m_title;

	private bool m_transparentOverlay;

	[Remote]
	public IEnumerable<string> BackgroundCollageImageLocations
	{
		get
		{
			return m_backgroundCollageImageLocations;
		}
		set
		{
			m_backgroundCollageImageLocations = value;
		}
	}

	[Remote]
	public string BackgroundImageLocation
	{
		get
		{
			return m_backgroundImageLocation;
		}
		set
		{
			m_backgroundImageLocation = value;
		}
	}

	[Remote]
	public bool BackgroundImageRendersAsIcon
	{
		get
		{
			return m_backgroundImageRendersAsIcon;
		}
		set
		{
			m_backgroundImageRendersAsIcon = value;
		}
	}

	[Remote]
	public string BodyText
	{
		get
		{
			return m_bodyText;
		}
		set
		{
			m_bodyText = value;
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
	public bool HoverDisabled
	{
		get
		{
			return m_hoverDisabled;
		}
		set
		{
			m_hoverDisabled = value;
		}
	}

	[Remote]
	public int ID
	{
		get
		{
			return m_iD;
		}
		set
		{
			m_iD = value;
		}
	}

	[Remote]
	public bool IsWide
	{
		get
		{
			return m_isWide;
		}
		set
		{
			m_isWide = value;
		}
	}

	[Remote]
	public string LinkLocation
	{
		get
		{
			return m_linkLocation;
		}
		set
		{
			m_linkLocation = value;
		}
	}

	[Remote]
	public int TileOrder
	{
		get
		{
			return m_tileOrder;
		}
		set
		{
			m_tileOrder = value;
		}
	}

	[Remote]
	public string Title
	{
		get
		{
			return m_title;
		}
		set
		{
			m_title = value;
		}
	}

	[Remote]
	public bool TransparentOverlay
	{
		get
		{
			return m_transparentOverlay;
		}
		set
		{
			m_transparentOverlay = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{9786d53b-4147-4e57-9d94-1d9f335d42b3}";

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
		writer.WriteAttributeString("Name", "BackgroundCollageImageLocations");
		DataConvert.WriteValueToXmlElement(writer, BackgroundCollageImageLocations, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "BackgroundImageLocation");
		DataConvert.WriteValueToXmlElement(writer, BackgroundImageLocation, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "BackgroundImageRendersAsIcon");
		DataConvert.WriteValueToXmlElement(writer, BackgroundImageRendersAsIcon, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "BodyText");
		DataConvert.WriteValueToXmlElement(writer, BodyText, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Description");
		DataConvert.WriteValueToXmlElement(writer, Description, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "HoverDisabled");
		DataConvert.WriteValueToXmlElement(writer, HoverDisabled, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ID");
		DataConvert.WriteValueToXmlElement(writer, ID, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsWide");
		DataConvert.WriteValueToXmlElement(writer, IsWide, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LinkLocation");
		DataConvert.WriteValueToXmlElement(writer, LinkLocation, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TileOrder");
		DataConvert.WriteValueToXmlElement(writer, TileOrder, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Title");
		DataConvert.WriteValueToXmlElement(writer, Title, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TransparentOverlay");
		DataConvert.WriteValueToXmlElement(writer, TransparentOverlay, serializationContext);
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
		case "BackgroundCollageImageLocations":
			flag = true;
			reader.ReadName();
			m_backgroundCollageImageLocations = reader.ReadList<string>();
			break;
		case "BackgroundImageLocation":
			flag = true;
			reader.ReadName();
			m_backgroundImageLocation = reader.ReadString();
			break;
		case "BackgroundImageRendersAsIcon":
			flag = true;
			reader.ReadName();
			m_backgroundImageRendersAsIcon = reader.ReadBoolean();
			break;
		case "BodyText":
			flag = true;
			reader.ReadName();
			m_bodyText = reader.ReadString();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			m_description = reader.ReadString();
			break;
		case "HoverDisabled":
			flag = true;
			reader.ReadName();
			m_hoverDisabled = reader.ReadBoolean();
			break;
		case "ID":
			flag = true;
			reader.ReadName();
			m_iD = reader.ReadInt32();
			break;
		case "IsWide":
			flag = true;
			reader.ReadName();
			m_isWide = reader.ReadBoolean();
			break;
		case "LinkLocation":
			flag = true;
			reader.ReadName();
			m_linkLocation = reader.ReadString();
			break;
		case "TileOrder":
			flag = true;
			reader.ReadName();
			m_tileOrder = reader.ReadInt32();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			m_title = reader.ReadString();
			break;
		case "TransparentOverlay":
			flag = true;
			reader.ReadName();
			m_transparentOverlay = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}
