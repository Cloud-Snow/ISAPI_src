using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ListCreationInformation", ValueObject = true, ServerTypeId = "{e247b7fc-095e-4ea4-a4c9-c5d373723d8c}")]
public class ListCreationInformation : ClientValueObject
{
	private string m_customSchemaXml;

	private IDictionary<string, string> m_dataSourceProperties;

	private string m_description;

	private int m_documentTemplateType;

	private QuickLaunchOptions m_quickLaunchOption;

	private Guid m_templateFeatureId;

	private int m_templateType;

	private string m_title;

	private string m_url;

	[Remote]
	public string CustomSchemaXml
	{
		get
		{
			return m_customSchemaXml;
		}
		set
		{
			m_customSchemaXml = value;
		}
	}

	[Remote]
	public IDictionary<string, string> DataSourceProperties
	{
		get
		{
			return m_dataSourceProperties;
		}
		set
		{
			m_dataSourceProperties = value;
		}
	}

	[Remote]
	public string Description
	{
		get
		{
			return m_description;
		}
		set
		{
			m_description = value;
		}
	}

	[Remote]
	public int DocumentTemplateType
	{
		get
		{
			return m_documentTemplateType;
		}
		set
		{
			m_documentTemplateType = value;
		}
	}

	[Remote]
	public QuickLaunchOptions QuickLaunchOption
	{
		get
		{
			return m_quickLaunchOption;
		}
		set
		{
			m_quickLaunchOption = value;
		}
	}

	[Remote]
	public Guid TemplateFeatureId
	{
		get
		{
			return m_templateFeatureId;
		}
		set
		{
			m_templateFeatureId = value;
		}
	}

	[Remote]
	public int TemplateType
	{
		get
		{
			return m_templateType;
		}
		set
		{
			m_templateType = value;
		}
	}

	[Remote]
	public string Title
	{
		get
		{
			return m_title;
		}
		set
		{
			m_title = value;
		}
	}

	[Remote]
	public string Url
	{
		get
		{
			return m_url;
		}
		set
		{
			m_url = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{e247b7fc-095e-4ea4-a4c9-c5d373723d8c}";

	public ListCreationInformation()
	{
		m_dataSourceProperties = new Dictionary<string, string>();
	}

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
		writer.WriteAttributeString("Name", "CustomSchemaXml");
		DataConvert.WriteValueToXmlElement(writer, CustomSchemaXml, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DataSourceProperties");
		DataConvert.WriteValueToXmlElement(writer, DataSourceProperties, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Description");
		DataConvert.WriteValueToXmlElement(writer, Description, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DocumentTemplateType");
		DataConvert.WriteValueToXmlElement(writer, DocumentTemplateType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "QuickLaunchOption");
		DataConvert.WriteValueToXmlElement(writer, QuickLaunchOption, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TemplateFeatureId");
		DataConvert.WriteValueToXmlElement(writer, TemplateFeatureId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TemplateType");
		DataConvert.WriteValueToXmlElement(writer, TemplateType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Title");
		DataConvert.WriteValueToXmlElement(writer, Title, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Url");
		DataConvert.WriteValueToXmlElement(writer, Url, serializationContext);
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
		case "CustomSchemaXml":
			flag = true;
			reader.ReadName();
			m_customSchemaXml = reader.ReadString();
			break;
		case "DataSourceProperties":
			flag = true;
			reader.ReadName();
			m_dataSourceProperties = reader.ReadDictionary<string>();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			m_description = reader.ReadString();
			break;
		case "DocumentTemplateType":
			flag = true;
			reader.ReadName();
			m_documentTemplateType = reader.ReadInt32();
			break;
		case "QuickLaunchOption":
			flag = true;
			reader.ReadName();
			m_quickLaunchOption = reader.ReadEnum<QuickLaunchOptions>();
			break;
		case "TemplateFeatureId":
			flag = true;
			reader.ReadName();
			m_templateFeatureId = reader.ReadGuid();
			break;
		case "TemplateType":
			flag = true;
			reader.ReadName();
			m_templateType = reader.ReadInt32();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			m_title = reader.ReadString();
			break;
		case "Url":
			flag = true;
			reader.ReadName();
			m_url = reader.ReadString();
			break;
		}
		return flag;
	}
}
