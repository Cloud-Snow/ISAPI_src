using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.ResultTable", ValueObject = true, ServerTypeId = "{6780df59-1036-4912-829b-432354f22656}")]
public sealed class ResultTable : ClientValueObject
{
	private string m_groupTemplateId;

	private string m_itemTemplateId;

	private IDictionary<string, object> m_properties;

	private string m_queryId;

	private string m_queryRuleId;

	private IEnumerable<IDictionary<string, object>> m_resultRows;

	private string m_resultTitle;

	private string m_resultTitleUrl;

	private int m_rowCount;

	private string m_tableType;

	private int m_totalRows;

	private int m_totalRowsIncludingDuplicates;

	[Remote]
	public string GroupTemplateId => m_groupTemplateId;

	[Remote]
	public string ItemTemplateId => m_itemTemplateId;

	[Remote]
	public IDictionary<string, object> Properties => m_properties;

	[Remote]
	public string QueryId => m_queryId;

	[Remote]
	public string QueryRuleId => m_queryRuleId;

	[Remote]
	public IEnumerable<IDictionary<string, object>> ResultRows => m_resultRows;

	[Remote]
	public string ResultTitle => m_resultTitle;

	[Remote]
	public string ResultTitleUrl => m_resultTitleUrl;

	[Remote]
	public int RowCount => m_rowCount;

	[Remote]
	public string TableType => m_tableType;

	[Remote]
	public int TotalRows => m_totalRows;

	[Remote]
	public int TotalRowsIncludingDuplicates => m_totalRowsIncludingDuplicates;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{6780df59-1036-4912-829b-432354f22656}";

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
		writer.WriteAttributeString("Name", "GroupTemplateId");
		DataConvert.WriteValueToXmlElement(writer, GroupTemplateId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ItemTemplateId");
		DataConvert.WriteValueToXmlElement(writer, ItemTemplateId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Properties");
		DataConvert.WriteValueToXmlElement(writer, Properties, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "QueryId");
		DataConvert.WriteValueToXmlElement(writer, QueryId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "QueryRuleId");
		DataConvert.WriteValueToXmlElement(writer, QueryRuleId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ResultRows");
		DataConvert.WriteValueToXmlElement(writer, ResultRows, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ResultTitle");
		DataConvert.WriteValueToXmlElement(writer, ResultTitle, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ResultTitleUrl");
		DataConvert.WriteValueToXmlElement(writer, ResultTitleUrl, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RowCount");
		DataConvert.WriteValueToXmlElement(writer, RowCount, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TableType");
		DataConvert.WriteValueToXmlElement(writer, TableType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TotalRows");
		DataConvert.WriteValueToXmlElement(writer, TotalRows, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TotalRowsIncludingDuplicates");
		DataConvert.WriteValueToXmlElement(writer, TotalRowsIncludingDuplicates, serializationContext);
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
		case "GroupTemplateId":
			flag = true;
			reader.ReadName();
			m_groupTemplateId = reader.ReadString();
			break;
		case "ItemTemplateId":
			flag = true;
			reader.ReadName();
			m_itemTemplateId = reader.ReadString();
			break;
		case "Properties":
			flag = true;
			reader.ReadName();
			m_properties = reader.ReadDictionary<object>();
			break;
		case "QueryId":
			flag = true;
			reader.ReadName();
			m_queryId = reader.ReadString();
			break;
		case "QueryRuleId":
			flag = true;
			reader.ReadName();
			m_queryRuleId = reader.ReadString();
			break;
		case "ResultRows":
			flag = true;
			reader.ReadName();
			m_resultRows = reader.ReadList<IDictionary<string, object>>();
			break;
		case "ResultTitle":
			flag = true;
			reader.ReadName();
			m_resultTitle = reader.ReadString();
			break;
		case "ResultTitleUrl":
			flag = true;
			reader.ReadName();
			m_resultTitleUrl = reader.ReadString();
			break;
		case "RowCount":
			flag = true;
			reader.ReadName();
			m_rowCount = reader.ReadInt32();
			break;
		case "TableType":
			flag = true;
			reader.ReadName();
			m_tableType = reader.ReadString();
			break;
		case "TotalRows":
			flag = true;
			reader.ReadName();
			m_totalRows = reader.ReadInt32();
			break;
		case "TotalRowsIncludingDuplicates":
			flag = true;
			reader.ReadName();
			m_totalRowsIncludingDuplicates = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
