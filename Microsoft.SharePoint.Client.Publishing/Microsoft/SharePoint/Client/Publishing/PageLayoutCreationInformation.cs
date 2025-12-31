using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.PageLayoutCreationInformation", ValueObject = true, ServerTypeId = "{d36987c1-ddf0-4e73-8b1a-e7e444ef3d3f}")]
public class PageLayoutCreationInformation : ClientValueObject
{
	private string m_associatedContentTypeId;

	private string m_masterPageUrl;

	private string m_newPageLayoutEditablePath;

	private string m_newPageLayoutNameWithoutExtension;

	private Web m_web;

	[Remote]
	public string AssociatedContentTypeId
	{
		get
		{
			return m_associatedContentTypeId;
		}
		set
		{
			m_associatedContentTypeId = value;
		}
	}

	[Remote]
	public string MasterPageUrl
	{
		get
		{
			return m_masterPageUrl;
		}
		set
		{
			m_masterPageUrl = value;
		}
	}

	[Remote]
	public string NewPageLayoutEditablePath
	{
		get
		{
			return m_newPageLayoutEditablePath;
		}
		set
		{
			m_newPageLayoutEditablePath = value;
		}
	}

	[Remote]
	public string NewPageLayoutNameWithoutExtension
	{
		get
		{
			return m_newPageLayoutNameWithoutExtension;
		}
		set
		{
			m_newPageLayoutNameWithoutExtension = value;
		}
	}

	[Remote]
	public Web Web
	{
		get
		{
			return m_web;
		}
		set
		{
			m_web = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{d36987c1-ddf0-4e73-8b1a-e7e444ef3d3f}";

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
		writer.WriteAttributeString("Name", "AssociatedContentTypeId");
		DataConvert.WriteValueToXmlElement(writer, AssociatedContentTypeId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "MasterPageUrl");
		DataConvert.WriteValueToXmlElement(writer, MasterPageUrl, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "NewPageLayoutEditablePath");
		DataConvert.WriteValueToXmlElement(writer, NewPageLayoutEditablePath, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "NewPageLayoutNameWithoutExtension");
		DataConvert.WriteValueToXmlElement(writer, NewPageLayoutNameWithoutExtension, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Web");
		DataConvert.WriteValueToXmlElement(writer, Web, serializationContext);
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
		case "AssociatedContentTypeId":
			flag = true;
			reader.ReadName();
			m_associatedContentTypeId = reader.ReadString();
			break;
		case "MasterPageUrl":
			flag = true;
			reader.ReadName();
			m_masterPageUrl = reader.ReadString();
			break;
		case "NewPageLayoutEditablePath":
			flag = true;
			reader.ReadName();
			m_newPageLayoutEditablePath = reader.ReadString();
			break;
		case "NewPageLayoutNameWithoutExtension":
			flag = true;
			reader.ReadName();
			m_newPageLayoutNameWithoutExtension = reader.ReadString();
			break;
		}
		return flag;
	}
}
