using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.QueryAutoCompletionMatch", ValueObject = true, ServerTypeId = "{a2d57556-71dd-447a-8b8f-00ef0ae9afd5}")]
public sealed class QueryAutoCompletionMatch : ClientValueObject
{
	private bool m_alternation;

	private string m_key;

	private long m_length;

	private string m_matchType;

	private double m_score;

	private string m_sourceName;

	private long m_start;

	private string m_value;

	[Remote]
	public bool Alternation
	{
		get
		{
			return m_alternation;
		}
		set
		{
			m_alternation = value;
		}
	}

	[Remote]
	public string Key
	{
		get
		{
			return m_key;
		}
		set
		{
			m_key = value;
		}
	}

	[Remote]
	public long Length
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
	public string MatchType
	{
		get
		{
			return m_matchType;
		}
		set
		{
			m_matchType = value;
		}
	}

	[Remote]
	public double Score
	{
		get
		{
			return m_score;
		}
		set
		{
			m_score = value;
		}
	}

	[Remote]
	public string SourceName
	{
		get
		{
			return m_sourceName;
		}
		set
		{
			m_sourceName = value;
		}
	}

	[Remote]
	public long Start
	{
		get
		{
			return m_start;
		}
		set
		{
			m_start = value;
		}
	}

	[Remote]
	public string Value
	{
		get
		{
			return m_value;
		}
		set
		{
			m_value = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{a2d57556-71dd-447a-8b8f-00ef0ae9afd5}";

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
		writer.WriteAttributeString("Name", "Alternation");
		DataConvert.WriteValueToXmlElement(writer, Alternation, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Key");
		DataConvert.WriteValueToXmlElement(writer, Key, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Length");
		DataConvert.WriteValueToXmlElement(writer, Length, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "MatchType");
		DataConvert.WriteValueToXmlElement(writer, MatchType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Score");
		DataConvert.WriteValueToXmlElement(writer, Score, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SourceName");
		DataConvert.WriteValueToXmlElement(writer, SourceName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Start");
		DataConvert.WriteValueToXmlElement(writer, Start, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Value");
		DataConvert.WriteValueToXmlElement(writer, Value, serializationContext);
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
		case "Alternation":
			flag = true;
			reader.ReadName();
			m_alternation = reader.ReadBoolean();
			break;
		case "Key":
			flag = true;
			reader.ReadName();
			m_key = reader.ReadString();
			break;
		case "Length":
			flag = true;
			reader.ReadName();
			m_length = reader.ReadInt64();
			break;
		case "MatchType":
			flag = true;
			reader.ReadName();
			m_matchType = reader.ReadString();
			break;
		case "Score":
			flag = true;
			reader.ReadName();
			m_score = reader.ReadDouble();
			break;
		case "SourceName":
			flag = true;
			reader.ReadName();
			m_sourceName = reader.ReadString();
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			m_start = reader.ReadInt64();
			break;
		case "Value":
			flag = true;
			reader.ReadName();
			m_value = reader.ReadString();
			break;
		}
		return flag;
	}
}
