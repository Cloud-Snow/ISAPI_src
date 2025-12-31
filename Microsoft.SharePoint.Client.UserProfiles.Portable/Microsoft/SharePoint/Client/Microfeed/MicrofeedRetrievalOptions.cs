using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedRetrievalOptions", ValueObject = true, ServerTypeId = "{7d6bf569-e2ef-4aea-a24e-c56d4412321d}")]
public class MicrofeedRetrievalOptions : ClientValueObject
{
	private MicrofeedContentFormattingOptions m_contentFormattingOption;

	private bool m_contentOnly;

	private bool m_dropAllSecurityTrimmablePosts;

	private bool m_gatherUnreadMentionCountForUser;

	private MicroBlogType m_includedTypes;

	private DateTime m_newerThan;

	private DateTime m_olderThan;

	private IList<string> m_postDefinitionFilter;

	private MicrofeedSortOrder m_resultSortOrder;

	private int m_threadCount;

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
	public bool ContentOnly
	{
		get
		{
			return m_contentOnly;
		}
		set
		{
			m_contentOnly = value;
		}
	}

	[Remote]
	public bool DropAllSecurityTrimmablePosts
	{
		get
		{
			return m_dropAllSecurityTrimmablePosts;
		}
		set
		{
			m_dropAllSecurityTrimmablePosts = value;
		}
	}

	[Remote]
	public bool GatherUnreadMentionCountForUser
	{
		get
		{
			return m_gatherUnreadMentionCountForUser;
		}
		set
		{
			m_gatherUnreadMentionCountForUser = value;
		}
	}

	[Remote]
	public MicroBlogType IncludedTypes
	{
		get
		{
			return m_includedTypes;
		}
		set
		{
			m_includedTypes = value;
		}
	}

	[Remote]
	public DateTime NewerThan
	{
		get
		{
			return m_newerThan;
		}
		set
		{
			m_newerThan = value;
		}
	}

	[Remote]
	public DateTime OlderThan
	{
		get
		{
			return m_olderThan;
		}
		set
		{
			m_olderThan = value;
		}
	}

	[Remote]
	public IList<string> PostDefinitionFilter
	{
		get
		{
			return m_postDefinitionFilter;
		}
		set
		{
			m_postDefinitionFilter = value;
		}
	}

	[Remote]
	public MicrofeedSortOrder ResultSortOrder
	{
		get
		{
			return m_resultSortOrder;
		}
		set
		{
			m_resultSortOrder = value;
		}
	}

	[Remote]
	public int ThreadCount
	{
		get
		{
			return m_threadCount;
		}
		set
		{
			m_threadCount = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{7d6bf569-e2ef-4aea-a24e-c56d4412321d}";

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
		writer.WriteAttributeString("Name", "ContentFormattingOption");
		DataConvert.WriteValueToXmlElement(writer, ContentFormattingOption, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ContentOnly");
		DataConvert.WriteValueToXmlElement(writer, ContentOnly, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DropAllSecurityTrimmablePosts");
		DataConvert.WriteValueToXmlElement(writer, DropAllSecurityTrimmablePosts, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "GatherUnreadMentionCountForUser");
		DataConvert.WriteValueToXmlElement(writer, GatherUnreadMentionCountForUser, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IncludedTypes");
		DataConvert.WriteValueToXmlElement(writer, IncludedTypes, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "NewerThan");
		DataConvert.WriteValueToXmlElement(writer, NewerThan, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "OlderThan");
		DataConvert.WriteValueToXmlElement(writer, OlderThan, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PostDefinitionFilter");
		DataConvert.WriteValueToXmlElement(writer, PostDefinitionFilter, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ResultSortOrder");
		DataConvert.WriteValueToXmlElement(writer, ResultSortOrder, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ThreadCount");
		DataConvert.WriteValueToXmlElement(writer, ThreadCount, serializationContext);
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
		case "ContentFormattingOption":
			flag = true;
			reader.ReadName();
			m_contentFormattingOption = reader.ReadEnum<MicrofeedContentFormattingOptions>();
			break;
		case "ContentOnly":
			flag = true;
			reader.ReadName();
			m_contentOnly = reader.ReadBoolean();
			break;
		case "DropAllSecurityTrimmablePosts":
			flag = true;
			reader.ReadName();
			m_dropAllSecurityTrimmablePosts = reader.ReadBoolean();
			break;
		case "GatherUnreadMentionCountForUser":
			flag = true;
			reader.ReadName();
			m_gatherUnreadMentionCountForUser = reader.ReadBoolean();
			break;
		case "IncludedTypes":
			flag = true;
			reader.ReadName();
			m_includedTypes = reader.ReadEnum<MicroBlogType>();
			break;
		case "NewerThan":
			flag = true;
			reader.ReadName();
			m_newerThan = reader.ReadDateTime();
			break;
		case "OlderThan":
			flag = true;
			reader.ReadName();
			m_olderThan = reader.ReadDateTime();
			break;
		case "PostDefinitionFilter":
			flag = true;
			reader.ReadName();
			m_postDefinitionFilter = reader.ReadList<string>();
			break;
		case "ResultSortOrder":
			flag = true;
			reader.ReadName();
			m_resultSortOrder = reader.ReadEnum<MicrofeedSortOrder>();
			break;
		case "ThreadCount":
			flag = true;
			reader.ReadName();
			m_threadCount = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
