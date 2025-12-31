using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.PopularQuery", ValueObject = true, ServerTypeId = "{cea115d6-87ec-4e1c-aa4a-b8d44d6cd10d}")]
public sealed class PopularQuery : ClientValueObject
{
	private int m_clickCount;

	private int m_lCID;

	private int m_queryCount;

	private string m_queryText;

	[Remote]
	public int ClickCount
	{
		get
		{
			return m_clickCount;
		}
		set
		{
			m_clickCount = value;
		}
	}

	[Remote]
	public int LCID
	{
		get
		{
			return m_lCID;
		}
		set
		{
			m_lCID = value;
		}
	}

	[Remote]
	public int QueryCount
	{
		get
		{
			return m_queryCount;
		}
		set
		{
			m_queryCount = value;
		}
	}

	[Remote]
	public string QueryText
	{
		get
		{
			return m_queryText;
		}
		set
		{
			m_queryText = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{cea115d6-87ec-4e1c-aa4a-b8d44d6cd10d}";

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
		writer.WriteAttributeString("Name", "ClickCount");
		DataConvert.WriteValueToXmlElement(writer, ClickCount, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LCID");
		DataConvert.WriteValueToXmlElement(writer, LCID, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "QueryCount");
		DataConvert.WriteValueToXmlElement(writer, QueryCount, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "QueryText");
		DataConvert.WriteValueToXmlElement(writer, QueryText, serializationContext);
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
		case "ClickCount":
			flag = true;
			reader.ReadName();
			m_clickCount = reader.ReadInt32();
			break;
		case "LCID":
			flag = true;
			reader.ReadName();
			m_lCID = reader.ReadInt32();
			break;
		case "QueryCount":
			flag = true;
			reader.ReadName();
			m_queryCount = reader.ReadInt32();
			break;
		case "QueryText":
			flag = true;
			reader.ReadName();
			m_queryText = reader.ReadString();
			break;
		}
		return flag;
	}
}
