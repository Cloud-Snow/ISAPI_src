using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialLink", ValueObject = true, ServerTypeId = "{31b25401-cec9-496e-a758-b0b280c1711e}")]
public class SocialLink : ClientValueObject
{
	private string m_text;

	private string m_uri;

	[Remote]
	public string Text
	{
		get
		{
			return m_text;
		}
		set
		{
			m_text = value;
		}
	}

	[Remote]
	public string Uri
	{
		get
		{
			return m_uri;
		}
		set
		{
			m_uri = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{31b25401-cec9-496e-a758-b0b280c1711e}";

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
		writer.WriteAttributeString("Name", "Text");
		DataConvert.WriteValueToXmlElement(writer, Text, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Uri");
		DataConvert.WriteValueToXmlElement(writer, Uri, serializationContext);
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
		case "Text":
			flag = true;
			reader.ReadName();
			m_text = reader.ReadString();
			break;
		case "Uri":
			flag = true;
			reader.ReadName();
			m_uri = reader.ReadString();
			break;
		}
		return flag;
	}
}
