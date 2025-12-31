using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.PublishingPageInformation", ValueObject = true, ServerTypeId = "{68f48886-1e99-4d5a-be5c-f0f0d53f371b}")]
public class PublishingPageInformation : ClientValueObject
{
	private Folder m_folder;

	private string m_name;

	private ListItem m_pageLayoutListItem;

	[Remote]
	public Folder Folder
	{
		get
		{
			return m_folder;
		}
		set
		{
			m_folder = value;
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

	[Remote]
	public ListItem PageLayoutListItem
	{
		get
		{
			return m_pageLayoutListItem;
		}
		set
		{
			m_pageLayoutListItem = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{68f48886-1e99-4d5a-be5c-f0f0d53f371b}";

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
		writer.WriteAttributeString("Name", "Folder");
		DataConvert.WriteValueToXmlElement(writer, Folder, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PageLayoutListItem");
		DataConvert.WriteValueToXmlElement(writer, PageLayoutListItem, serializationContext);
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
		string text;
		if ((text = peekedName) != null && text == "Name")
		{
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
		}
		return flag;
	}
}
