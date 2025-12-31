using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedThreadCollection", ValueObject = true, ServerTypeId = "{b1046032-7e28-4b9e-a0c7-c1a3043e3ea0}")]
public class MicrofeedThreadCollection : ClientValueObjectCollection<MicrofeedThread>
{
	private int m_currentUserUnreadMentionCount;

	private DateTime m_newestProcessed;

	private DateTime m_oldestProcessed;

	[Remote]
	public int CurrentUserUnreadMentionCount => m_currentUserUnreadMentionCount;

	[Remote]
	public DateTime NewestProcessed => m_newestProcessed;

	[Remote]
	public DateTime OldestProcessed => m_oldestProcessed;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{b1046032-7e28-4b9e-a0c7-c1a3043e3ea0}";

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
		writer.WriteAttributeString("Name", "CurrentUserUnreadMentionCount");
		DataConvert.WriteValueToXmlElement(writer, CurrentUserUnreadMentionCount, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "NewestProcessed");
		DataConvert.WriteValueToXmlElement(writer, NewestProcessed, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "OldestProcessed");
		DataConvert.WriteValueToXmlElement(writer, OldestProcessed, serializationContext);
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
		case "CurrentUserUnreadMentionCount":
			flag = true;
			reader.ReadName();
			m_currentUserUnreadMentionCount = reader.ReadInt32();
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
		}
		return flag;
	}
}
