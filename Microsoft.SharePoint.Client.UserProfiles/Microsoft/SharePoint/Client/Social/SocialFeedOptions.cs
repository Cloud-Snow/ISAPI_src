using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialFeedOptions", ValueObject = true, ServerTypeId = "{86cfc806-c9bb-448a-aed2-c7ff9a5b7ee6}")]
public class SocialFeedOptions : ClientValueObject
{
	private int m_maxThreadCount;

	private DateTime m_newerThan;

	private DateTime m_olderThan;

	private SocialFeedSortOrder m_sortOrder;

	[Remote]
	public int MaxThreadCount
	{
		get
		{
			return m_maxThreadCount;
		}
		set
		{
			m_maxThreadCount = value;
		}
	}

	[Remote]
	public DateTime NewerThan
	{
		get
		{
			return m_newerThan;
		}
		set
		{
			m_newerThan = value;
		}
	}

	[Remote]
	public DateTime OlderThan
	{
		get
		{
			return m_olderThan;
		}
		set
		{
			m_olderThan = value;
		}
	}

	[Remote]
	public SocialFeedSortOrder SortOrder
	{
		get
		{
			return m_sortOrder;
		}
		set
		{
			m_sortOrder = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{86cfc806-c9bb-448a-aed2-c7ff9a5b7ee6}";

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
		writer.WriteAttributeString("Name", "MaxThreadCount");
		DataConvert.WriteValueToXmlElement(writer, MaxThreadCount, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "NewerThan");
		DataConvert.WriteValueToXmlElement(writer, NewerThan, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "OlderThan");
		DataConvert.WriteValueToXmlElement(writer, OlderThan, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SortOrder");
		DataConvert.WriteValueToXmlElement(writer, SortOrder, serializationContext);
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
		case "MaxThreadCount":
			flag = true;
			reader.ReadName();
			m_maxThreadCount = reader.ReadInt32();
			break;
		case "NewerThan":
			flag = true;
			reader.ReadName();
			m_newerThan = reader.ReadDateTime();
			break;
		case "OlderThan":
			flag = true;
			reader.ReadName();
			m_olderThan = reader.ReadDateTime();
			break;
		case "SortOrder":
			flag = true;
			reader.ReadName();
			m_sortOrder = reader.ReadEnum<SocialFeedSortOrder>();
			break;
		}
		return flag;
	}
}
