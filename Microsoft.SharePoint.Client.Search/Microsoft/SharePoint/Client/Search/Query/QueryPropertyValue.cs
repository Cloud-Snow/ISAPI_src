using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.QueryPropertyValue", ValueObject = true, ServerTypeId = "{b25ba502-71d7-4ae4-a701-4ca2fb1223be}")]
public class QueryPropertyValue : ClientValueObject
{
	private bool m_boolVal;

	private int m_intVal;

	private int m_queryPropertyValueTypeIndex;

	private string[] m_strArray;

	private string m_strVal;

	[Remote]
	public bool BoolVal
	{
		get
		{
			return m_boolVal;
		}
		set
		{
			m_boolVal = value;
		}
	}

	[Remote]
	public int IntVal
	{
		get
		{
			return m_intVal;
		}
		set
		{
			m_intVal = value;
		}
	}

	[Remote]
	public int QueryPropertyValueTypeIndex
	{
		get
		{
			return m_queryPropertyValueTypeIndex;
		}
		set
		{
			m_queryPropertyValueTypeIndex = value;
		}
	}

	[Remote]
	public string[] StrArray
	{
		get
		{
			return m_strArray;
		}
		set
		{
			m_strArray = value;
		}
	}

	[Remote]
	public string StrVal
	{
		get
		{
			return m_strVal;
		}
		set
		{
			m_strVal = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{b25ba502-71d7-4ae4-a701-4ca2fb1223be}";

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
		writer.WriteAttributeString("Name", "BoolVal");
		DataConvert.WriteValueToXmlElement(writer, BoolVal, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IntVal");
		DataConvert.WriteValueToXmlElement(writer, IntVal, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "QueryPropertyValueTypeIndex");
		DataConvert.WriteValueToXmlElement(writer, QueryPropertyValueTypeIndex, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "StrArray");
		DataConvert.WriteValueToXmlElement(writer, StrArray, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "StrVal");
		DataConvert.WriteValueToXmlElement(writer, StrVal, serializationContext);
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
		case "BoolVal":
			flag = true;
			reader.ReadName();
			m_boolVal = reader.ReadBoolean();
			break;
		case "IntVal":
			flag = true;
			reader.ReadName();
			m_intVal = reader.ReadInt32();
			break;
		case "QueryPropertyValueTypeIndex":
			flag = true;
			reader.ReadName();
			m_queryPropertyValueTypeIndex = reader.ReadInt32();
			break;
		case "StrArray":
			flag = true;
			reader.ReadName();
			m_strArray = reader.ReadStringArray();
			break;
		case "StrVal":
			flag = true;
			reader.ReadName();
			m_strVal = reader.ReadString();
			break;
		}
		return flag;
	}
}
