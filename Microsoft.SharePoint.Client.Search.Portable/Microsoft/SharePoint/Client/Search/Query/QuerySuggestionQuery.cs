using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.QuerySuggestionQuery", ValueObject = true, ServerTypeId = "{44908c33-c578-4342-905a-ee284b67b415}")]
public sealed class QuerySuggestionQuery : ClientValueObject
{
	private bool m_isPersonal;

	private string m_query;

	[Remote]
	public bool IsPersonal
	{
		get
		{
			return m_isPersonal;
		}
		set
		{
			m_isPersonal = value;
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

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{44908c33-c578-4342-905a-ee284b67b415}";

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
		writer.WriteAttributeString("Name", "IsPersonal");
		DataConvert.WriteValueToXmlElement(writer, IsPersonal, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Query");
		DataConvert.WriteValueToXmlElement(writer, Query, serializationContext);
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
		case "IsPersonal":
			flag = true;
			reader.ReadName();
			m_isPersonal = reader.ReadBoolean();
			break;
		case "Query":
			flag = true;
			reader.ReadName();
			m_query = reader.ReadString();
			break;
		}
		return flag;
	}
}
