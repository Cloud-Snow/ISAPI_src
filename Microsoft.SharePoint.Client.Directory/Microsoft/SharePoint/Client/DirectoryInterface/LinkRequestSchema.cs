using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.LinkRequestSchema", ValueObject = true, ServerTypeId = "{2b7e4f2b-9778-4508-9c7e-85bccc9972c3}")]
public class LinkRequestSchema : ClientValueObject
{
	private int m_count;

	private bool m_includeTotalCount;

	private string m_name;

	private int m_offset;

	[Remote]
	public int Count
	{
		get
		{
			return m_count;
		}
		set
		{
			m_count = value;
		}
	}

	[Remote]
	public bool IncludeTotalCount
	{
		get
		{
			return m_includeTotalCount;
		}
		set
		{
			m_includeTotalCount = value;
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
	public int Offset
	{
		get
		{
			return m_offset;
		}
		set
		{
			m_offset = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{2b7e4f2b-9778-4508-9c7e-85bccc9972c3}";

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
		writer.WriteAttributeString("Name", "Count");
		DataConvert.WriteValueToXmlElement(writer, Count, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IncludeTotalCount");
		DataConvert.WriteValueToXmlElement(writer, IncludeTotalCount, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Offset");
		DataConvert.WriteValueToXmlElement(writer, Offset, serializationContext);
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
		case "Count":
			flag = true;
			reader.ReadName();
			m_count = reader.ReadInt32();
			break;
		case "IncludeTotalCount":
			flag = true;
			reader.ReadName();
			m_includeTotalCount = reader.ReadBoolean();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		case "Offset":
			flag = true;
			reader.ReadName();
			m_offset = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
