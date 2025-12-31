using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.QuerySuggestionRange", ValueObject = true, ServerTypeId = "{6b42d4ee-3341-42eb-84b8-9dae18493482}")]
public sealed class QuerySuggestionRange : ClientValueObject
{
	private int m_length;

	private int m_start;

	[Remote]
	public int Length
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
	public int Start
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

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{6b42d4ee-3341-42eb-84b8-9dae18493482}";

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
		writer.WriteAttributeString("Name", "Length");
		DataConvert.WriteValueToXmlElement(writer, Length, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Start");
		DataConvert.WriteValueToXmlElement(writer, Start, serializationContext);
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
		case "Length":
			flag = true;
			reader.ReadName();
			m_length = reader.ReadInt32();
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			m_start = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
