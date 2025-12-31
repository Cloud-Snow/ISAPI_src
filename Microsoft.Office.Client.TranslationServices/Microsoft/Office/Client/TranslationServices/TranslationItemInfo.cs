using System;
using System.ComponentModel;
using System.Xml;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Client.TranslationServices;

[ScriptType("SP.Translation.TranslationItemInfo", ValueObject = true, ServerTypeId = "{f1a935c2-8e02-42e8-9391-86bfe6d56f06}")]
public class TranslationItemInfo : ClientValueObject
{
	private bool m_canceled;

	private string m_errorMessage;

	private bool m_failed;

	private bool m_inProgress;

	private string m_inputFile;

	private bool m_notStarted;

	private string m_outputFile;

	private TranslationResult m_result;

	private bool m_succeeded;

	private Guid m_translationId;

	[Remote]
	public bool Canceled => m_canceled;

	[Remote]
	public string ErrorMessage => m_errorMessage;

	[Remote]
	public bool Failed => m_failed;

	[Remote]
	public bool InProgress => m_inProgress;

	[Remote]
	public string InputFile => m_inputFile;

	[Remote]
	public bool NotStarted => m_notStarted;

	[Remote]
	public string OutputFile => m_outputFile;

	[Remote]
	public TranslationResult Result => m_result;

	[Remote]
	public bool Succeeded => m_succeeded;

	[Remote]
	public Guid TranslationId => m_translationId;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{f1a935c2-8e02-42e8-9391-86bfe6d56f06}";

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
		writer.WriteAttributeString("Name", "ErrorMessage");
		DataConvert.WriteValueToXmlElement(writer, ErrorMessage, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Failed");
		DataConvert.WriteValueToXmlElement(writer, Failed, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "InProgress");
		DataConvert.WriteValueToXmlElement(writer, InProgress, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "InputFile");
		DataConvert.WriteValueToXmlElement(writer, InputFile, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "NotStarted");
		DataConvert.WriteValueToXmlElement(writer, NotStarted, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "OutputFile");
		DataConvert.WriteValueToXmlElement(writer, OutputFile, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Result");
		DataConvert.WriteValueToXmlElement(writer, Result, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Succeeded");
		DataConvert.WriteValueToXmlElement(writer, Succeeded, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TranslationId");
		DataConvert.WriteValueToXmlElement(writer, TranslationId, serializationContext);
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
		case "ErrorMessage":
			flag = true;
			reader.ReadName();
			m_errorMessage = reader.ReadString();
			break;
		case "Failed":
			flag = true;
			reader.ReadName();
			m_failed = reader.ReadBoolean();
			break;
		case "InProgress":
			flag = true;
			reader.ReadName();
			m_inProgress = reader.ReadBoolean();
			break;
		case "InputFile":
			flag = true;
			reader.ReadName();
			m_inputFile = reader.ReadString();
			break;
		case "NotStarted":
			flag = true;
			reader.ReadName();
			m_notStarted = reader.ReadBoolean();
			break;
		case "OutputFile":
			flag = true;
			reader.ReadName();
			m_outputFile = reader.ReadString();
			break;
		case "Result":
			flag = true;
			reader.ReadName();
			m_result = reader.ReadEnum<TranslationResult>();
			break;
		case "Succeeded":
			flag = true;
			reader.ReadName();
			m_succeeded = reader.ReadBoolean();
			break;
		case "TranslationId":
			flag = true;
			reader.ReadName();
			m_translationId = reader.ReadGuid();
			break;
		}
		return flag;
	}
}
