using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.ImageRendition", ValueObject = true, ServerTypeId = "{cb63161f-1f15-446f-9ba9-af89ae03cd45}")]
public class ImageRendition : ClientValueObject
{
	private string m_group;

	private int m_height;

	private int m_id;

	private int m_idCsom;

	private string m_name;

	private int m_version;

	private int m_width;

	[Remote]
	public string Group
	{
		get
		{
			return m_group;
		}
		set
		{
			m_group = value;
		}
	}

	[Remote]
	public int Height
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
	public int Id => m_id;

	[Remote]
	internal int IdCsom
	{
		get
		{
			return m_idCsom;
		}
		set
		{
			m_idCsom = value;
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
	public int Version => m_version;

	[Remote]
	public int Width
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
	public override string TypeId => "{cb63161f-1f15-446f-9ba9-af89ae03cd45}";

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
		writer.WriteAttributeString("Name", "Group");
		DataConvert.WriteValueToXmlElement(writer, Group, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Height");
		DataConvert.WriteValueToXmlElement(writer, Height, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IdCsom");
		DataConvert.WriteValueToXmlElement(writer, IdCsom, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Version");
		DataConvert.WriteValueToXmlElement(writer, Version, serializationContext);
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
		case "Group":
			flag = true;
			reader.ReadName();
			m_group = reader.ReadString();
			break;
		case "Height":
			flag = true;
			reader.ReadName();
			m_height = reader.ReadInt32();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			m_id = reader.ReadInt32();
			break;
		case "IdCsom":
			flag = true;
			reader.ReadName();
			m_idCsom = reader.ReadInt32();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		case "Version":
			flag = true;
			reader.ReadName();
			m_version = reader.ReadInt32();
			break;
		case "Width":
			flag = true;
			reader.ReadName();
			m_width = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
