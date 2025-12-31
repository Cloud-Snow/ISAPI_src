using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.QueryAutoCompletionResults", ValueObject = true, ServerTypeId = "{a18d0722-e006-476b-b783-8f64c2859507}")]
public sealed class QueryAutoCompletionResults : ClientValueObject
{
	private long m_coreExecutionTimeMs;

	private string m_correlationId;

	private IEnumerable<QueryAutoCompletion> m_queries;

	[Remote]
	public long CoreExecutionTimeMs
	{
		get
		{
			return m_coreExecutionTimeMs;
		}
		set
		{
			m_coreExecutionTimeMs = value;
		}
	}

	[Remote]
	public string CorrelationId
	{
		get
		{
			return m_correlationId;
		}
		set
		{
			m_correlationId = value;
		}
	}

	[Remote]
	public IEnumerable<QueryAutoCompletion> Queries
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
	public override string TypeId => "{a18d0722-e006-476b-b783-8f64c2859507}";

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
		writer.WriteAttributeString("Name", "CoreExecutionTimeMs");
		DataConvert.WriteValueToXmlElement(writer, CoreExecutionTimeMs, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CorrelationId");
		DataConvert.WriteValueToXmlElement(writer, CorrelationId, serializationContext);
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
		case "CoreExecutionTimeMs":
			flag = true;
			reader.ReadName();
			m_coreExecutionTimeMs = reader.ReadInt64();
			break;
		case "CorrelationId":
			flag = true;
			reader.ReadName();
			m_correlationId = reader.ReadString();
			break;
		case "Queries":
			flag = true;
			reader.ReadName();
			m_queries = reader.ReadList<QueryAutoCompletion>();
			break;
		}
		return flag;
	}
}
