using System;
using System.ComponentModel;
using System.Xml;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Search.WebControls;

[ScriptType("Microsoft.Office.Server.Search.WebControls.ControlMessage", ValueObject = true, ServerTypeId = "{d3dfef63-4d44-497d-b936-047135645ad7}")]
public class ControlMessage : ClientValueObject
{
	private int m_code;

	private string m_correlationID;

	private bool m_encodeDetails;

	private string m_header;

	private MessageLevel m_level;

	private string m_messageDetails;

	private string m_messageDetailsForViewers;

	private string m_serverTypeId;

	private bool m_showForViewerUsers;

	private bool m_showInEditModeOnly;

	private string m_stackTrace;

	private string m_type;

	[Remote]
	public int code => m_code;

	[Remote]
	public string correlationID => m_correlationID;

	[Remote]
	public bool encodeDetails => m_encodeDetails;

	[Remote]
	public string header => m_header;

	[Remote]
	public MessageLevel level => m_level;

	[Remote]
	public string messageDetails => m_messageDetails;

	[Remote]
	public string messageDetailsForViewers => m_messageDetailsForViewers;

	[Remote]
	public string serverTypeId => m_serverTypeId;

	[Remote]
	public bool showForViewerUsers => m_showForViewerUsers;

	[Remote]
	public bool showInEditModeOnly => m_showInEditModeOnly;

	[Remote]
	public string stackTrace => m_stackTrace;

	[Remote]
	public string type => m_type;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{d3dfef63-4d44-497d-b936-047135645ad7}";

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
		writer.WriteAttributeString("Name", "code");
		DataConvert.WriteValueToXmlElement(writer, code, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "correlationID");
		DataConvert.WriteValueToXmlElement(writer, correlationID, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "encodeDetails");
		DataConvert.WriteValueToXmlElement(writer, encodeDetails, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "header");
		DataConvert.WriteValueToXmlElement(writer, header, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "level");
		DataConvert.WriteValueToXmlElement(writer, level, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "messageDetails");
		DataConvert.WriteValueToXmlElement(writer, messageDetails, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "messageDetailsForViewers");
		DataConvert.WriteValueToXmlElement(writer, messageDetailsForViewers, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "serverTypeId");
		DataConvert.WriteValueToXmlElement(writer, serverTypeId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "showForViewerUsers");
		DataConvert.WriteValueToXmlElement(writer, showForViewerUsers, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "showInEditModeOnly");
		DataConvert.WriteValueToXmlElement(writer, showInEditModeOnly, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "stackTrace");
		DataConvert.WriteValueToXmlElement(writer, stackTrace, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "type");
		DataConvert.WriteValueToXmlElement(writer, type, serializationContext);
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
		case "code":
			flag = true;
			reader.ReadName();
			m_code = reader.ReadInt32();
			break;
		case "correlationID":
			flag = true;
			reader.ReadName();
			m_correlationID = reader.ReadString();
			break;
		case "encodeDetails":
			flag = true;
			reader.ReadName();
			m_encodeDetails = reader.ReadBoolean();
			break;
		case "header":
			flag = true;
			reader.ReadName();
			m_header = reader.ReadString();
			break;
		case "level":
			flag = true;
			reader.ReadName();
			m_level = reader.ReadEnum<MessageLevel>();
			break;
		case "messageDetails":
			flag = true;
			reader.ReadName();
			m_messageDetails = reader.ReadString();
			break;
		case "messageDetailsForViewers":
			flag = true;
			reader.ReadName();
			m_messageDetailsForViewers = reader.ReadString();
			break;
		case "serverTypeId":
			flag = true;
			reader.ReadName();
			m_serverTypeId = reader.ReadString();
			break;
		case "showForViewerUsers":
			flag = true;
			reader.ReadName();
			m_showForViewerUsers = reader.ReadBoolean();
			break;
		case "showInEditModeOnly":
			flag = true;
			reader.ReadName();
			m_showInEditModeOnly = reader.ReadBoolean();
			break;
		case "stackTrace":
			flag = true;
			reader.ReadName();
			m_stackTrace = reader.ReadString();
			break;
		case "type":
			flag = true;
			reader.ReadName();
			m_type = reader.ReadString();
			break;
		}
		return flag;
	}
}
