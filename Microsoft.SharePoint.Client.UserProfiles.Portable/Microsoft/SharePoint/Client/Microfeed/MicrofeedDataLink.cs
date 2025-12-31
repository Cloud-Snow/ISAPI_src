using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedDataLink", ValueObject = true, ServerTypeId = "{b75fd87c-c0f0-4a07-b46d-a63c7240eafc}")]
public sealed class MicrofeedDataLink : ClientValueObject
{
	private MicrofeedDataLinkType m_dataLinkType;

	private DateTime m_dateTimeValue;

	private string m_name;

	private string m_placeHolderName;

	private string m_stringValue;

	private Guid m_uniqueId;

	private string m_uriValue;

	[Remote]
	public MicrofeedDataLinkType DataLinkType
	{
		get
		{
			return m_dataLinkType;
		}
		set
		{
			m_dataLinkType = value;
		}
	}

	[Remote]
	public DateTime DateTimeValue
	{
		get
		{
			return m_dateTimeValue;
		}
		set
		{
			m_dateTimeValue = value;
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
	public string PlaceHolderName
	{
		get
		{
			return m_placeHolderName;
		}
		set
		{
			m_placeHolderName = value;
		}
	}

	[Remote]
	public string StringValue
	{
		get
		{
			return m_stringValue;
		}
		set
		{
			m_stringValue = value;
		}
	}

	[Remote]
	public Guid UniqueId
	{
		get
		{
			return m_uniqueId;
		}
		set
		{
			m_uniqueId = value;
		}
	}

	[Remote]
	public string UriValue
	{
		get
		{
			return m_uriValue;
		}
		set
		{
			m_uriValue = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{b75fd87c-c0f0-4a07-b46d-a63c7240eafc}";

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
		writer.WriteAttributeString("Name", "DataLinkType");
		DataConvert.WriteValueToXmlElement(writer, DataLinkType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DateTimeValue");
		DataConvert.WriteValueToXmlElement(writer, DateTimeValue, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PlaceHolderName");
		DataConvert.WriteValueToXmlElement(writer, PlaceHolderName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "StringValue");
		DataConvert.WriteValueToXmlElement(writer, StringValue, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "UniqueId");
		DataConvert.WriteValueToXmlElement(writer, UniqueId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "UriValue");
		DataConvert.WriteValueToXmlElement(writer, UriValue, serializationContext);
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
		case "DataLinkType":
			flag = true;
			reader.ReadName();
			m_dataLinkType = reader.ReadEnum<MicrofeedDataLinkType>();
			break;
		case "DateTimeValue":
			flag = true;
			reader.ReadName();
			m_dateTimeValue = reader.ReadDateTime();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		case "PlaceHolderName":
			flag = true;
			reader.ReadName();
			m_placeHolderName = reader.ReadString();
			break;
		case "StringValue":
			flag = true;
			reader.ReadName();
			m_stringValue = reader.ReadString();
			break;
		case "UniqueId":
			flag = true;
			reader.ReadName();
			m_uniqueId = reader.ReadGuid();
			break;
		case "UriValue":
			flag = true;
			reader.ReadName();
			m_uriValue = reader.ReadString();
			break;
		}
		return flag;
	}
}
