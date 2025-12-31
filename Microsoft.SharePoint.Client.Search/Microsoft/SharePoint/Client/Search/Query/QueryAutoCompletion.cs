using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.QueryAutoCompletion", ValueObject = true, ServerTypeId = "{a2967d9c-4de2-4b3e-b803-dde07acede25}")]
public sealed class QueryAutoCompletion : ClientValueObject
{
	private IEnumerable<QueryAutoCompletionMatch> m_matches;

	private string m_query;

	private double m_score;

	private string m_source;

	[Remote]
	public IEnumerable<QueryAutoCompletionMatch> Matches
	{
		get
		{
			return m_matches;
		}
		set
		{
			m_matches = value;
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
	public string Source
	{
		get
		{
			return m_source;
		}
		set
		{
			m_source = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{a2967d9c-4de2-4b3e-b803-dde07acede25}";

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
		writer.WriteAttributeString("Name", "Matches");
		DataConvert.WriteValueToXmlElement(writer, Matches, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Query");
		DataConvert.WriteValueToXmlElement(writer, Query, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Score");
		DataConvert.WriteValueToXmlElement(writer, Score, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Source");
		DataConvert.WriteValueToXmlElement(writer, Source, serializationContext);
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
		case "Matches":
			flag = true;
			reader.ReadName();
			m_matches = reader.ReadList<QueryAutoCompletionMatch>();
			break;
		case "Query":
			flag = true;
			reader.ReadName();
			m_query = reader.ReadString();
			break;
		case "Score":
			flag = true;
			reader.ReadName();
			m_score = reader.ReadDouble();
			break;
		case "Source":
			flag = true;
			reader.ReadName();
			m_source = reader.ReadString();
			break;
		}
		return flag;
	}
}
