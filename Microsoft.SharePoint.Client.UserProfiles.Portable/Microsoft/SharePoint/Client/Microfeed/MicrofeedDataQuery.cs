using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedDataQuery", ValueObject = true, ServerTypeId = "{8ed10755-cc38-4099-875a-8f82d6a62303}")]
public class MicrofeedDataQuery : ClientValueObject
{
	private uint m_itemLimit;

	private string m_query;

	private string[] m_viewFields;

	private bool m_viewFieldsOnly;

	[Remote]
	public uint ItemLimit
	{
		get
		{
			return m_itemLimit;
		}
		set
		{
			m_itemLimit = value;
		}
	}

	[Remote]
	public string Query
	{
		get
		{
			return m_query;
		}
		set
		{
			m_query = value;
		}
	}

	[Remote]
	public string[] ViewFields
	{
		get
		{
			return m_viewFields;
		}
		set
		{
			m_viewFields = value;
		}
	}

	[Remote]
	public bool ViewFieldsOnly
	{
		get
		{
			return m_viewFieldsOnly;
		}
		set
		{
			m_viewFieldsOnly = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{8ed10755-cc38-4099-875a-8f82d6a62303}";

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
		writer.WriteAttributeString("Name", "ItemLimit");
		DataConvert.WriteValueToXmlElement(writer, ItemLimit, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Query");
		DataConvert.WriteValueToXmlElement(writer, Query, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ViewFields");
		DataConvert.WriteValueToXmlElement(writer, ViewFields, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ViewFieldsOnly");
		DataConvert.WriteValueToXmlElement(writer, ViewFieldsOnly, serializationContext);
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
		case "ItemLimit":
			flag = true;
			reader.ReadName();
			m_itemLimit = reader.ReadUInt32();
			break;
		case "Query":
			flag = true;
			reader.ReadName();
			m_query = reader.ReadString();
			break;
		case "ViewFields":
			flag = true;
			reader.ReadName();
			m_viewFields = reader.ReadStringArray();
			break;
		case "ViewFieldsOnly":
			flag = true;
			reader.ReadName();
			m_viewFieldsOnly = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}
