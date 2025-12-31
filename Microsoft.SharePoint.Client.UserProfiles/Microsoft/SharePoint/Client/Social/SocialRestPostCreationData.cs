using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialRestPostCreationData", ValueObject = true, ServerTypeId = "{330a9a57-2b1e-499d-b5db-93953c5c5001}")]
public class SocialRestPostCreationData : ClientValueObject
{
	private string m_iD;

	private SocialPostCreationData m_creationData;

	[Remote]
	public string ID
	{
		get
		{
			return m_iD;
		}
		set
		{
			m_iD = value;
		}
	}

	[Remote]
	public SocialPostCreationData creationData
	{
		get
		{
			return m_creationData;
		}
		set
		{
			m_creationData = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{330a9a57-2b1e-499d-b5db-93953c5c5001}";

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
		writer.WriteAttributeString("Name", "ID");
		DataConvert.WriteValueToXmlElement(writer, ID, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "creationData");
		DataConvert.WriteValueToXmlElement(writer, creationData, serializationContext);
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
		case "ID":
			flag = true;
			reader.ReadName();
			m_iD = reader.ReadString();
			break;
		case "creationData":
			flag = true;
			reader.ReadName();
			m_creationData = reader.Read<SocialPostCreationData>();
			break;
		}
		return flag;
	}
}
