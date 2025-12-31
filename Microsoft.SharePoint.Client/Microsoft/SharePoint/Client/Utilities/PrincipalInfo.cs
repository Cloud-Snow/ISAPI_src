using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Utilities;

[ScriptType("SP.Utilities.PrincipalInfo", ValueObject = true, ServerTypeId = "{c88e4d2e-768d-4065-9da4-d2880e08733e}")]
public sealed class PrincipalInfo : ClientValueObject
{
	private string m_department;

	private string m_displayName;

	private string m_email;

	private string m_jobTitle;

	private string m_loginName;

	private string m_mobile;

	private int m_principalId;

	private PrincipalType m_principalType;

	private string m_sIPAddress;

	[Remote]
	public string Department => m_department;

	[Remote]
	public string DisplayName => m_displayName;

	[Remote]
	public string Email => m_email;

	[Remote]
	public string JobTitle => m_jobTitle;

	[Remote]
	public string LoginName => m_loginName;

	[Remote]
	public string Mobile => m_mobile;

	[Remote]
	public int PrincipalId => m_principalId;

	[Remote]
	public PrincipalType PrincipalType => m_principalType;

	[Remote]
	public string SIPAddress => m_sIPAddress;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{c88e4d2e-768d-4065-9da4-d2880e08733e}";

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
		writer.WriteAttributeString("Name", "Department");
		DataConvert.WriteValueToXmlElement(writer, Department, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DisplayName");
		DataConvert.WriteValueToXmlElement(writer, DisplayName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Email");
		DataConvert.WriteValueToXmlElement(writer, Email, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "JobTitle");
		DataConvert.WriteValueToXmlElement(writer, JobTitle, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LoginName");
		DataConvert.WriteValueToXmlElement(writer, LoginName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Mobile");
		DataConvert.WriteValueToXmlElement(writer, Mobile, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PrincipalId");
		DataConvert.WriteValueToXmlElement(writer, PrincipalId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PrincipalType");
		DataConvert.WriteValueToXmlElement(writer, PrincipalType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SIPAddress");
		DataConvert.WriteValueToXmlElement(writer, SIPAddress, serializationContext);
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
		case "Department":
			flag = true;
			reader.ReadName();
			m_department = reader.ReadString();
			break;
		case "DisplayName":
			flag = true;
			reader.ReadName();
			m_displayName = reader.ReadString();
			break;
		case "Email":
			flag = true;
			reader.ReadName();
			m_email = reader.ReadString();
			break;
		case "JobTitle":
			flag = true;
			reader.ReadName();
			m_jobTitle = reader.ReadString();
			break;
		case "LoginName":
			flag = true;
			reader.ReadName();
			m_loginName = reader.ReadString();
			break;
		case "Mobile":
			flag = true;
			reader.ReadName();
			m_mobile = reader.ReadString();
			break;
		case "PrincipalId":
			flag = true;
			reader.ReadName();
			m_principalId = reader.ReadInt32();
			break;
		case "PrincipalType":
			flag = true;
			reader.ReadName();
			m_principalType = reader.ReadEnum<PrincipalType>();
			break;
		case "SIPAddress":
			flag = true;
			reader.ReadName();
			m_sIPAddress = reader.ReadString();
			break;
		}
		return flag;
	}

	public PrincipalInfo()
	{
	}
}
