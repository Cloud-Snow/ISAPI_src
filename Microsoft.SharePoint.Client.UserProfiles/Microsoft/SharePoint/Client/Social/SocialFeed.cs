using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialFeed", ValueObject = true, ServerTypeId = "{0eb7d3ea-3238-4caa-9d34-7ad86514b18b}")]
public class SocialFeed : ClientValueObject
{
	private SocialFeedAttributes m_attributes;

	private DateTime m_newestProcessed;

	private DateTime m_oldestProcessed;

	private SocialThread[] m_threads;

	private int m_unreadMentionCount;

	[Remote]
	public SocialFeedAttributes Attributes => m_attributes;

	[Remote]
	public DateTime NewestProcessed => m_newestProcessed;

	[Remote]
	public DateTime OldestProcessed => m_oldestProcessed;

	[Remote]
	public SocialThread[] Threads => m_threads;

	[Remote]
	public int UnreadMentionCount => m_unreadMentionCount;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{0eb7d3ea-3238-4caa-9d34-7ad86514b18b}";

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
		writer.WriteAttributeString("Name", "Attributes");
		DataConvert.WriteValueToXmlElement(writer, Attributes, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "NewestProcessed");
		DataConvert.WriteValueToXmlElement(writer, NewestProcessed, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "OldestProcessed");
		DataConvert.WriteValueToXmlElement(writer, OldestProcessed, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Threads");
		DataConvert.WriteValueToXmlElement(writer, Threads, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "UnreadMentionCount");
		DataConvert.WriteValueToXmlElement(writer, UnreadMentionCount, serializationContext);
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
		case "Attributes":
			flag = true;
			reader.ReadName();
			m_attributes = reader.ReadEnum<SocialFeedAttributes>();
			break;
		case "NewestProcessed":
			flag = true;
			reader.ReadName();
			m_newestProcessed = reader.ReadDateTime();
			break;
		case "OldestProcessed":
			flag = true;
			reader.ReadName();
			m_oldestProcessed = reader.ReadDateTime();
			break;
		case "Threads":
			flag = true;
			reader.ReadName();
			m_threads = reader.ReadArray<SocialThread>();
			break;
		case "UnreadMentionCount":
			flag = true;
			reader.ReadName();
			m_unreadMentionCount = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
