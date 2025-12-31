using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TaxonomyFieldValue", ValueObject = true, ServerTypeId = "{19e70ed0-4177-456b-8156-015e4d163ff8}")]
public class TaxonomyFieldValue : ClientValueObject
{
	private string m_label;

	private string m_termGuid;

	private int m_wssId;

	[Remote]
	public string Label
	{
		get
		{
			return m_label;
		}
		set
		{
			m_label = value;
		}
	}

	[Remote]
	public string TermGuid
	{
		get
		{
			return m_termGuid;
		}
		set
		{
			m_termGuid = value;
		}
	}

	[Remote]
	public int WssId
	{
		get
		{
			return m_wssId;
		}
		set
		{
			m_wssId = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{19e70ed0-4177-456b-8156-015e4d163ff8}";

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
		writer.WriteAttributeString("Name", "Label");
		DataConvert.WriteValueToXmlElement(writer, Label, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TermGuid");
		DataConvert.WriteValueToXmlElement(writer, TermGuid, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "WssId");
		DataConvert.WriteValueToXmlElement(writer, WssId, serializationContext);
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
		case "Label":
			flag = true;
			reader.ReadName();
			m_label = reader.ReadString();
			break;
		case "TermGuid":
			flag = true;
			reader.ReadName();
			m_termGuid = reader.ReadString();
			break;
		case "WssId":
			flag = true;
			reader.ReadName();
			m_wssId = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
