using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.Sort", ValueObject = true, ServerTypeId = "{2cd54ef7-c2b3-4405-bce3-ec521d35a7eb}")]
public sealed class Sort : ClientValueObject
{
	private SortDirection m_direction;

	private string m_property;

	[Remote]
	public SortDirection Direction
	{
		get
		{
			return m_direction;
		}
		set
		{
			m_direction = value;
		}
	}

	[Remote]
	public string Property
	{
		get
		{
			return m_property;
		}
		set
		{
			m_property = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{2cd54ef7-c2b3-4405-bce3-ec521d35a7eb}";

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
		writer.WriteAttributeString("Name", "Direction");
		DataConvert.WriteValueToXmlElement(writer, Direction, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Property");
		DataConvert.WriteValueToXmlElement(writer, Property, serializationContext);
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
		case "Direction":
			flag = true;
			reader.ReadName();
			m_direction = reader.ReadEnum<SortDirection>();
			break;
		case "Property":
			flag = true;
			reader.ReadName();
			m_property = reader.ReadString();
			break;
		}
		return flag;
	}
}
