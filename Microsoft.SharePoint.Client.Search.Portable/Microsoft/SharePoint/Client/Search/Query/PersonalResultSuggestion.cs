using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.PersonalResultSuggestion", ValueObject = true, ServerTypeId = "{aafd94af-525a-4759-8410-f571a26f04bc}")]
public sealed class PersonalResultSuggestion : ClientValueObject
{
	private string m_highlightedTitle;

	private bool m_isBestBet;

	private string m_title;

	private string m_url;

	[Remote]
	public string HighlightedTitle
	{
		get
		{
			return m_highlightedTitle;
		}
		set
		{
			m_highlightedTitle = value;
		}
	}

	[Remote]
	public bool IsBestBet
	{
		get
		{
			return m_isBestBet;
		}
		set
		{
			m_isBestBet = value;
		}
	}

	[Remote]
	public string Title
	{
		get
		{
			return m_title;
		}
		set
		{
			m_title = value;
		}
	}

	[Remote]
	public string Url
	{
		get
		{
			return m_url;
		}
		set
		{
			m_url = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{aafd94af-525a-4759-8410-f571a26f04bc}";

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
		writer.WriteAttributeString("Name", "HighlightedTitle");
		DataConvert.WriteValueToXmlElement(writer, HighlightedTitle, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsBestBet");
		DataConvert.WriteValueToXmlElement(writer, IsBestBet, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Title");
		DataConvert.WriteValueToXmlElement(writer, Title, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Url");
		DataConvert.WriteValueToXmlElement(writer, Url, serializationContext);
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
		case "HighlightedTitle":
			flag = true;
			reader.ReadName();
			m_highlightedTitle = reader.ReadString();
			break;
		case "IsBestBet":
			flag = true;
			reader.ReadName();
			m_isBestBet = reader.ReadBoolean();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			m_title = reader.ReadString();
			break;
		case "Url":
			flag = true;
			reader.ReadName();
			m_url = reader.ReadString();
			break;
		}
		return flag;
	}
}
