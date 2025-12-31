using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.ReorderingRule", ValueObject = true, ServerTypeId = "{d8566f46-74b1-4d92-ba88-0efd23b36f71}")]
public sealed class ReorderingRule : ClientValueObject
{
	private int m_boost;

	private ReorderingRuleMatchType m_matchType;

	private string m_matchValue;

	[Remote]
	public int Boost
	{
		get
		{
			return m_boost;
		}
		set
		{
			m_boost = value;
		}
	}

	[Remote]
	public ReorderingRuleMatchType MatchType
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
	public string MatchValue
	{
		get
		{
			return m_matchValue;
		}
		set
		{
			m_matchValue = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{d8566f46-74b1-4d92-ba88-0efd23b36f71}";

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
		writer.WriteAttributeString("Name", "Boost");
		DataConvert.WriteValueToXmlElement(writer, Boost, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "MatchType");
		DataConvert.WriteValueToXmlElement(writer, MatchType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "MatchValue");
		DataConvert.WriteValueToXmlElement(writer, MatchValue, serializationContext);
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
		case "Boost":
			flag = true;
			reader.ReadName();
			m_boost = reader.ReadInt32();
			break;
		case "MatchType":
			flag = true;
			reader.ReadName();
			m_matchType = reader.ReadEnum<ReorderingRuleMatchType>();
			break;
		case "MatchValue":
			flag = true;
			reader.ReadName();
			m_matchValue = reader.ReadString();
			break;
		}
		return flag;
	}
}
