using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.UsageInfo", ValueObject = true, ServerTypeId = "{7ec28504-35f9-4fcf-a09f-401024417292}")]
public class UsageInfo : ClientValueObject
{
	private long m_bandwidth;

	private long m_discussionStorage;

	private long m_hits;

	private long m_storage;

	private double m_storagePercentageUsed;

	private long m_visits;

	[Remote]
	public long Bandwidth => m_bandwidth;

	[Remote]
	public long DiscussionStorage => m_discussionStorage;

	[Remote]
	public long Hits => m_hits;

	[Remote]
	public long Storage => m_storage;

	[Remote]
	public double StoragePercentageUsed => m_storagePercentageUsed;

	[Remote]
	public long Visits => m_visits;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{7ec28504-35f9-4fcf-a09f-401024417292}";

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
		writer.WriteAttributeString("Name", "Bandwidth");
		DataConvert.WriteValueToXmlElement(writer, Bandwidth, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DiscussionStorage");
		DataConvert.WriteValueToXmlElement(writer, DiscussionStorage, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Hits");
		DataConvert.WriteValueToXmlElement(writer, Hits, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Storage");
		DataConvert.WriteValueToXmlElement(writer, Storage, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "StoragePercentageUsed");
		DataConvert.WriteValueToXmlElement(writer, StoragePercentageUsed, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Visits");
		DataConvert.WriteValueToXmlElement(writer, Visits, serializationContext);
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
		case "Bandwidth":
			flag = true;
			reader.ReadName();
			m_bandwidth = reader.ReadInt64();
			break;
		case "DiscussionStorage":
			flag = true;
			reader.ReadName();
			m_discussionStorage = reader.ReadInt64();
			break;
		case "Hits":
			flag = true;
			reader.ReadName();
			m_hits = reader.ReadInt64();
			break;
		case "Storage":
			flag = true;
			reader.ReadName();
			m_storage = reader.ReadInt64();
			break;
		case "StoragePercentageUsed":
			flag = true;
			reader.ReadName();
			m_storagePercentageUsed = reader.ReadDouble();
			break;
		case "Visits":
			flag = true;
			reader.ReadName();
			m_visits = reader.ReadInt64();
			break;
		}
		return flag;
	}

	public UsageInfo()
	{
	}
}
