using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedPostOptions", ValueObject = true, ServerTypeId = "{05945c4b-7e45-4d35-a8af-d672e62a3973}")]
public class MicrofeedPostOptions : ClientValueObject
{
	private string m_content;

	private MicrofeedContentFormattingOptions m_contentFormattingOption;

	private MicrofeedDataLinkCollection m_dataLinks;

	private string m_definitionName;

	private MicrofeedLink m_mediaLink;

	private IList<string> m_peopleList;

	private string m_postSource;

	private string m_postSourceUri;

	private string m_refThread_ReferenceID;

	private string m_refThread_RefReply;

	private string m_refThread_RefRoot;

	private string m_targetActor;

	private bool m_updateStatusText;

	[Remote]
	public string Content
	{
		get
		{
			return m_content;
		}
		set
		{
			m_content = value;
		}
	}

	[Remote]
	public MicrofeedContentFormattingOptions ContentFormattingOption
	{
		get
		{
			return m_contentFormattingOption;
		}
		set
		{
			m_contentFormattingOption = value;
		}
	}

	[Remote]
	public MicrofeedDataLinkCollection DataLinks
	{
		get
		{
			return m_dataLinks;
		}
		set
		{
			m_dataLinks = value;
		}
	}

	[Remote]
	public string DefinitionName
	{
		get
		{
			return m_definitionName;
		}
		set
		{
			m_definitionName = value;
		}
	}

	[Remote]
	public MicrofeedLink MediaLink
	{
		get
		{
			return m_mediaLink;
		}
		set
		{
			m_mediaLink = value;
		}
	}

	[Remote]
	public IList<string> PeopleList
	{
		get
		{
			return m_peopleList;
		}
		set
		{
			m_peopleList = value;
		}
	}

	[Remote]
	public string PostSource
	{
		get
		{
			return m_postSource;
		}
		set
		{
			m_postSource = value;
		}
	}

	[Remote]
	public string PostSourceUri
	{
		get
		{
			return m_postSourceUri;
		}
		set
		{
			m_postSourceUri = value;
		}
	}

	[Remote]
	public string RefThread_ReferenceID
	{
		get
		{
			return m_refThread_ReferenceID;
		}
		set
		{
			m_refThread_ReferenceID = value;
		}
	}

	[Remote]
	public string RefThread_RefReply
	{
		get
		{
			return m_refThread_RefReply;
		}
		set
		{
			m_refThread_RefReply = value;
		}
	}

	[Remote]
	public string RefThread_RefRoot
	{
		get
		{
			return m_refThread_RefRoot;
		}
		set
		{
			m_refThread_RefRoot = value;
		}
	}

	[Remote]
	public string TargetActor
	{
		get
		{
			return m_targetActor;
		}
		set
		{
			m_targetActor = value;
		}
	}

	[Remote]
	public bool UpdateStatusText
	{
		get
		{
			return m_updateStatusText;
		}
		set
		{
			m_updateStatusText = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{05945c4b-7e45-4d35-a8af-d672e62a3973}";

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
		writer.WriteAttributeString("Name", "Content");
		DataConvert.WriteValueToXmlElement(writer, Content, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ContentFormattingOption");
		DataConvert.WriteValueToXmlElement(writer, ContentFormattingOption, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DataLinks");
		DataConvert.WriteValueToXmlElement(writer, DataLinks, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DefinitionName");
		DataConvert.WriteValueToXmlElement(writer, DefinitionName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "MediaLink");
		DataConvert.WriteValueToXmlElement(writer, MediaLink, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PeopleList");
		DataConvert.WriteValueToXmlElement(writer, PeopleList, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PostSource");
		DataConvert.WriteValueToXmlElement(writer, PostSource, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PostSourceUri");
		DataConvert.WriteValueToXmlElement(writer, PostSourceUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RefThread_ReferenceID");
		DataConvert.WriteValueToXmlElement(writer, RefThread_ReferenceID, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RefThread_RefReply");
		DataConvert.WriteValueToXmlElement(writer, RefThread_RefReply, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RefThread_RefRoot");
		DataConvert.WriteValueToXmlElement(writer, RefThread_RefRoot, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TargetActor");
		DataConvert.WriteValueToXmlElement(writer, TargetActor, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "UpdateStatusText");
		DataConvert.WriteValueToXmlElement(writer, UpdateStatusText, serializationContext);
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
		case "Content":
			flag = true;
			reader.ReadName();
			m_content = reader.ReadString();
			break;
		case "ContentFormattingOption":
			flag = true;
			reader.ReadName();
			m_contentFormattingOption = reader.ReadEnum<MicrofeedContentFormattingOptions>();
			break;
		case "DataLinks":
			flag = true;
			reader.ReadName();
			m_dataLinks = reader.Read<MicrofeedDataLinkCollection>();
			break;
		case "DefinitionName":
			flag = true;
			reader.ReadName();
			m_definitionName = reader.ReadString();
			break;
		case "MediaLink":
			flag = true;
			reader.ReadName();
			m_mediaLink = reader.Read<MicrofeedLink>();
			break;
		case "PeopleList":
			flag = true;
			reader.ReadName();
			m_peopleList = reader.ReadList<string>();
			break;
		case "PostSource":
			flag = true;
			reader.ReadName();
			m_postSource = reader.ReadString();
			break;
		case "PostSourceUri":
			flag = true;
			reader.ReadName();
			m_postSourceUri = reader.ReadString();
			break;
		case "RefThread_ReferenceID":
			flag = true;
			reader.ReadName();
			m_refThread_ReferenceID = reader.ReadString();
			break;
		case "RefThread_RefReply":
			flag = true;
			reader.ReadName();
			m_refThread_RefReply = reader.ReadString();
			break;
		case "RefThread_RefRoot":
			flag = true;
			reader.ReadName();
			m_refThread_RefRoot = reader.ReadString();
			break;
		case "TargetActor":
			flag = true;
			reader.ReadName();
			m_targetActor = reader.ReadString();
			break;
		case "UpdateStatusText":
			flag = true;
			reader.ReadName();
			m_updateStatusText = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}
