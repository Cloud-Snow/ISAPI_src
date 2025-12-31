using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialExceptionDetails", ValueObject = true, ServerTypeId = "{36c795aa-1404-48d0-91e7-da9daa513aaf}")]
public class SocialExceptionDetails : ClientValueObject
{
	private int m_internalErrorCode;

	private string m_internalMessage;

	private string m_internalStackTrace;

	private string m_internalTypeName;

	private SocialStatusCode m_status;

	[Remote]
	public int InternalErrorCode => m_internalErrorCode;

	[Remote]
	public string InternalMessage => m_internalMessage;

	[Remote]
	public string InternalStackTrace => m_internalStackTrace;

	[Remote]
	public string InternalTypeName => m_internalTypeName;

	[Remote]
	public SocialStatusCode Status => m_status;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{36c795aa-1404-48d0-91e7-da9daa513aaf}";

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
		writer.WriteAttributeString("Name", "InternalErrorCode");
		DataConvert.WriteValueToXmlElement(writer, InternalErrorCode, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "InternalMessage");
		DataConvert.WriteValueToXmlElement(writer, InternalMessage, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "InternalStackTrace");
		DataConvert.WriteValueToXmlElement(writer, InternalStackTrace, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "InternalTypeName");
		DataConvert.WriteValueToXmlElement(writer, InternalTypeName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Status");
		DataConvert.WriteValueToXmlElement(writer, Status, serializationContext);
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
		case "InternalErrorCode":
			flag = true;
			reader.ReadName();
			m_internalErrorCode = reader.ReadInt32();
			break;
		case "InternalMessage":
			flag = true;
			reader.ReadName();
			m_internalMessage = reader.ReadString();
			break;
		case "InternalStackTrace":
			flag = true;
			reader.ReadName();
			m_internalStackTrace = reader.ReadString();
			break;
		case "InternalTypeName":
			flag = true;
			reader.ReadName();
			m_internalTypeName = reader.ReadString();
			break;
		case "Status":
			flag = true;
			reader.ReadName();
			m_status = reader.ReadEnum<SocialStatusCode>();
			break;
		}
		return flag;
	}
}
