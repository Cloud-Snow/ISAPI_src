using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;
using Microsoft.Office.Server.Search.WebControls;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.ResultTableCollection", ValueObject = true, ServerTypeId = "{11f20d08-7f42-49c1-8c0c-8ee4c32b203e}")]
public sealed class ResultTableCollection : ClientValueObjectCollection<ResultTable>
{
	private int m_elapsedTime;

	private IDictionary<string, object> m_properties;

	private IDictionary<string, ControlMessage> m_queryErrors;

	private string m_queryId;

	private string m_spellingSuggestion;

	private IList<Guid> m_triggeredRules;

	[Remote]
	public int ElapsedTime
	{
		get
		{
			return m_elapsedTime;
		}
		set
		{
			m_elapsedTime = value;
		}
	}

	[Remote]
	public IDictionary<string, object> Properties => m_properties;

	[Remote]
	public IDictionary<string, ControlMessage> QueryErrors => m_queryErrors;

	[Remote]
	public string QueryId => m_queryId;

	[Remote]
	public string SpellingSuggestion => m_spellingSuggestion;

	[Remote]
	public IList<Guid> TriggeredRules => m_triggeredRules;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{11f20d08-7f42-49c1-8c0c-8ee4c32b203e}";

	[EditorBrowsable(EditorBrowsableState.Never)]
	protected override string ChildItemsName => "ResultTables";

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
		writer.WriteAttributeString("Name", "ElapsedTime");
		DataConvert.WriteValueToXmlElement(writer, ElapsedTime, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Properties");
		DataConvert.WriteValueToXmlElement(writer, Properties, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "QueryErrors");
		DataConvert.WriteValueToXmlElement(writer, QueryErrors, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "QueryId");
		DataConvert.WriteValueToXmlElement(writer, QueryId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SpellingSuggestion");
		DataConvert.WriteValueToXmlElement(writer, SpellingSuggestion, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TriggeredRules");
		DataConvert.WriteValueToXmlElement(writer, TriggeredRules, serializationContext);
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
		case "ElapsedTime":
			flag = true;
			reader.ReadName();
			m_elapsedTime = reader.ReadInt32();
			break;
		case "Properties":
			flag = true;
			reader.ReadName();
			m_properties = reader.ReadDictionary<object>();
			break;
		case "QueryErrors":
			flag = true;
			reader.ReadName();
			m_queryErrors = reader.ReadDictionary<ControlMessage>();
			break;
		case "QueryId":
			flag = true;
			reader.ReadName();
			m_queryId = reader.ReadString();
			break;
		case "SpellingSuggestion":
			flag = true;
			reader.ReadName();
			m_spellingSuggestion = reader.ReadString();
			break;
		case "TriggeredRules":
			flag = true;
			reader.ReadName();
			m_triggeredRules = reader.ReadList<Guid>();
			break;
		}
		return flag;
	}
}
