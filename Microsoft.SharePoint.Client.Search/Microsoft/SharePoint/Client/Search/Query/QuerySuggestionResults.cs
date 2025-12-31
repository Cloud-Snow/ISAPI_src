using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.QuerySuggestionResults", ValueObject = true, ServerTypeId = "{ef071cb4-7fab-4e8d-9480-f15d30dc696d}")]
public sealed class QuerySuggestionResults : ClientValueObject
{
	private string[] m_peopleNames;

	private PersonalResultSuggestion[] m_personalResults;

	private QuerySuggestionQuery[] m_queries;

	[Remote]
	public string[] PeopleNames
	{
		get
		{
			return m_peopleNames;
		}
		set
		{
			m_peopleNames = value;
		}
	}

	[Remote]
	public PersonalResultSuggestion[] PersonalResults
	{
		get
		{
			return m_personalResults;
		}
		set
		{
			m_personalResults = value;
		}
	}

	[Remote]
	public QuerySuggestionQuery[] Queries
	{
		get
		{
			return m_queries;
		}
		set
		{
			m_queries = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{ef071cb4-7fab-4e8d-9480-f15d30dc696d}";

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
		writer.WriteAttributeString("Name", "PeopleNames");
		DataConvert.WriteValueToXmlElement(writer, PeopleNames, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PersonalResults");
		DataConvert.WriteValueToXmlElement(writer, PersonalResults, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Queries");
		DataConvert.WriteValueToXmlElement(writer, Queries, serializationContext);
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
		case "PeopleNames":
			flag = true;
			reader.ReadName();
			m_peopleNames = reader.ReadStringArray();
			break;
		case "PersonalResults":
			flag = true;
			reader.ReadName();
			m_personalResults = reader.ReadArray<PersonalResultSuggestion>();
			break;
		case "Queries":
			flag = true;
			reader.ReadName();
			m_queries = reader.ReadArray<QuerySuggestionQuery>();
			break;
		}
		return flag;
	}
}
