using System;
using System.ComponentModel;
using System.Xml;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Client.TranslationServices;

[ScriptType("SP.Translation.TranslationJobInfo", ValueObject = true, ServerTypeId = "{39b8cbdb-b9f4-4a97-bcf9-b2f28359bf2a}")]
public class TranslationJobInfo : ClientValueObject
{
	private bool m_canceled;

	private DateTime m_cancelTime;

	private Guid m_jobId;

	private string m_name;

	private bool m_partiallySubmitted;

	private DateTime m_submittedTime;

	[Remote]
	public bool Canceled => m_canceled;

	[Remote]
	public DateTime CancelTime => m_cancelTime;

	[Remote]
	public Guid JobId => m_jobId;

	[Remote]
	public string Name => m_name;

	[Remote]
	public bool PartiallySubmitted => m_partiallySubmitted;

	[Remote]
	public DateTime SubmittedTime => m_submittedTime;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{39b8cbdb-b9f4-4a97-bcf9-b2f28359bf2a}";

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
		writer.WriteAttributeString("Name", "Canceled");
		DataConvert.WriteValueToXmlElement(writer, Canceled, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CancelTime");
		DataConvert.WriteValueToXmlElement(writer, CancelTime, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "JobId");
		DataConvert.WriteValueToXmlElement(writer, JobId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PartiallySubmitted");
		DataConvert.WriteValueToXmlElement(writer, PartiallySubmitted, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SubmittedTime");
		DataConvert.WriteValueToXmlElement(writer, SubmittedTime, serializationContext);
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
		case "Canceled":
			flag = true;
			reader.ReadName();
			m_canceled = reader.ReadBoolean();
			break;
		case "CancelTime":
			flag = true;
			reader.ReadName();
			m_cancelTime = reader.ReadDateTime();
			break;
		case "JobId":
			flag = true;
			reader.ReadName();
			m_jobId = reader.ReadGuid();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		case "PartiallySubmitted":
			flag = true;
			reader.ReadName();
			m_partiallySubmitted = reader.ReadBoolean();
			break;
		case "SubmittedTime":
			flag = true;
			reader.ReadName();
			m_submittedTime = reader.ReadDateTime();
			break;
		}
		return flag;
	}
}
