using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RenderListDataParameters", ValueObject = true, ServerTypeId = "{ae2d69b3-12fa-4ecb-ba76-bba24d51e83d}")]
public class RenderListDataParameters : ClientValueObject
{
	private string m_folderServerRelativeUrl;

	private string m_paging;

	private RenderListDataOptions m_renderOptions;

	private string m_viewXml;

	[Remote]
	public string FolderServerRelativeUrl
	{
		get
		{
			return m_folderServerRelativeUrl;
		}
		set
		{
			m_folderServerRelativeUrl = value;
		}
	}

	[Remote]
	public string Paging
	{
		get
		{
			return m_paging;
		}
		set
		{
			m_paging = value;
		}
	}

	[Remote]
	public RenderListDataOptions RenderOptions
	{
		get
		{
			return m_renderOptions;
		}
		set
		{
			m_renderOptions = value;
		}
	}

	[Remote]
	public string ViewXml
	{
		get
		{
			return m_viewXml;
		}
		set
		{
			m_viewXml = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{ae2d69b3-12fa-4ecb-ba76-bba24d51e83d}";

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
		writer.WriteAttributeString("Name", "FolderServerRelativeUrl");
		DataConvert.WriteValueToXmlElement(writer, FolderServerRelativeUrl, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Paging");
		DataConvert.WriteValueToXmlElement(writer, Paging, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RenderOptions");
		DataConvert.WriteValueToXmlElement(writer, RenderOptions, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ViewXml");
		DataConvert.WriteValueToXmlElement(writer, ViewXml, serializationContext);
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
		case "FolderServerRelativeUrl":
			flag = true;
			reader.ReadName();
			m_folderServerRelativeUrl = reader.ReadString();
			break;
		case "Paging":
			flag = true;
			reader.ReadName();
			m_paging = reader.ReadString();
			break;
		case "RenderOptions":
			flag = true;
			reader.ReadName();
			m_renderOptions = reader.ReadEnum<RenderListDataOptions>();
			break;
		case "ViewXml":
			flag = true;
			reader.ReadName();
			m_viewXml = reader.ReadString();
			break;
		}
		return flag;
	}
}
