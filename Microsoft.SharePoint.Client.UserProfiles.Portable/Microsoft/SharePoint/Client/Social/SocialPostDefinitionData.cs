using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialPostDefinitionData", ValueObject = true, ServerTypeId = "{0dea3db3-d522-4691-ab98-9b5ffe6a613f}")]
public class SocialPostDefinitionData : ClientValueObject
{
	private SocialPostDefinitionDataItem[] m_items;

	private string m_name;

	[Remote]
	public SocialPostDefinitionDataItem[] Items
	{
		get
		{
			return m_items;
		}
		set
		{
			m_items = value;
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			return m_name;
		}
		set
		{
			m_name = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{0dea3db3-d522-4691-ab98-9b5ffe6a613f}";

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
		writer.WriteAttributeString("Name", "Items");
		DataConvert.WriteValueToXmlElement(writer, Items, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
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
		case "Items":
			flag = true;
			reader.ReadName();
			m_items = reader.ReadArray<SocialPostDefinitionDataItem>();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		}
		return flag;
	}
}
