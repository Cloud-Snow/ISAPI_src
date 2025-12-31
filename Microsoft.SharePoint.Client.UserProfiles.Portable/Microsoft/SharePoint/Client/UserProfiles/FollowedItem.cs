using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.FollowedItem", ValueObject = true, ServerTypeId = "{ee324d8c-2232-4163-bba5-38138a571ca7}")]
public class FollowedItem : ClientValueObject
{
	private IDictionary<string, object> m_data;

	private string m_fileType;

	private string m_fileTypeProgid;

	private string m_flags;

	private Guid m_groupId;

	private bool m_hasFeed;

	private bool m_hidden;

	private string m_iconUrl;

	private int m_itemId;

	private FollowedItemType m_itemType;

	private Guid m_listId;

	private string m_parentUrl;

	private int m_pinned;

	private string m_serverUrlProgid;

	private Guid m_siteId;

	private int m_subtype;

	private string m_title;

	private Guid m_uniqueId;

	private string m_url;

	private Guid m_webId;

	[Remote]
	public IDictionary<string, object> Data
	{
		get
		{
			return m_data;
		}
		set
		{
			m_data = value;
		}
	}

	[Remote]
	public string FileType
	{
		get
		{
			return m_fileType;
		}
		set
		{
			m_fileType = value;
		}
	}

	[Remote]
	public string FileTypeProgid
	{
		get
		{
			return m_fileTypeProgid;
		}
		set
		{
			m_fileTypeProgid = value;
		}
	}

	[Remote]
	public string Flags
	{
		get
		{
			return m_flags;
		}
		set
		{
			m_flags = value;
		}
	}

	[Remote]
	public Guid GroupId
	{
		get
		{
			return m_groupId;
		}
		set
		{
			m_groupId = value;
		}
	}

	[Remote]
	public bool HasFeed
	{
		get
		{
			return m_hasFeed;
		}
		set
		{
			m_hasFeed = value;
		}
	}

	[Remote]
	public bool Hidden
	{
		get
		{
			return m_hidden;
		}
		set
		{
			m_hidden = value;
		}
	}

	[Remote]
	public string IconUrl
	{
		get
		{
			return m_iconUrl;
		}
		set
		{
			m_iconUrl = value;
		}
	}

	[Remote]
	public int ItemId
	{
		get
		{
			return m_itemId;
		}
		set
		{
			m_itemId = value;
		}
	}

	[Remote]
	public FollowedItemType ItemType
	{
		get
		{
			return m_itemType;
		}
		set
		{
			m_itemType = value;
		}
	}

	[Remote]
	public Guid ListId
	{
		get
		{
			return m_listId;
		}
		set
		{
			m_listId = value;
		}
	}

	[Remote]
	public string ParentUrl
	{
		get
		{
			return m_parentUrl;
		}
		set
		{
			m_parentUrl = value;
		}
	}

	[Remote]
	public int Pinned
	{
		get
		{
			return m_pinned;
		}
		set
		{
			m_pinned = value;
		}
	}

	[Remote]
	public string ServerUrlProgid
	{
		get
		{
			return m_serverUrlProgid;
		}
		set
		{
			m_serverUrlProgid = value;
		}
	}

	[Remote]
	public Guid SiteId
	{
		get
		{
			return m_siteId;
		}
		set
		{
			m_siteId = value;
		}
	}

	[Remote]
	public int Subtype
	{
		get
		{
			return m_subtype;
		}
		set
		{
			m_subtype = value;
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
	public Guid UniqueId
	{
		get
		{
			return m_uniqueId;
		}
		set
		{
			m_uniqueId = value;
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

	[Remote]
	public Guid WebId
	{
		get
		{
			return m_webId;
		}
		set
		{
			m_webId = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{ee324d8c-2232-4163-bba5-38138a571ca7}";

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
		writer.WriteAttributeString("Name", "Data");
		DataConvert.WriteValueToXmlElement(writer, Data, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "FileType");
		DataConvert.WriteValueToXmlElement(writer, FileType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "FileTypeProgid");
		DataConvert.WriteValueToXmlElement(writer, FileTypeProgid, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Flags");
		DataConvert.WriteValueToXmlElement(writer, Flags, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "GroupId");
		DataConvert.WriteValueToXmlElement(writer, GroupId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "HasFeed");
		DataConvert.WriteValueToXmlElement(writer, HasFeed, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Hidden");
		DataConvert.WriteValueToXmlElement(writer, Hidden, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IconUrl");
		DataConvert.WriteValueToXmlElement(writer, IconUrl, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ItemId");
		DataConvert.WriteValueToXmlElement(writer, ItemId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ItemType");
		DataConvert.WriteValueToXmlElement(writer, ItemType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ListId");
		DataConvert.WriteValueToXmlElement(writer, ListId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ParentUrl");
		DataConvert.WriteValueToXmlElement(writer, ParentUrl, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Pinned");
		DataConvert.WriteValueToXmlElement(writer, Pinned, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ServerUrlProgid");
		DataConvert.WriteValueToXmlElement(writer, ServerUrlProgid, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SiteId");
		DataConvert.WriteValueToXmlElement(writer, SiteId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Subtype");
		DataConvert.WriteValueToXmlElement(writer, Subtype, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Title");
		DataConvert.WriteValueToXmlElement(writer, Title, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "UniqueId");
		DataConvert.WriteValueToXmlElement(writer, UniqueId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Url");
		DataConvert.WriteValueToXmlElement(writer, Url, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "WebId");
		DataConvert.WriteValueToXmlElement(writer, WebId, serializationContext);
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
		case "Data":
			flag = true;
			reader.ReadName();
			m_data = reader.ReadDictionary<object>();
			break;
		case "FileType":
			flag = true;
			reader.ReadName();
			m_fileType = reader.ReadString();
			break;
		case "FileTypeProgid":
			flag = true;
			reader.ReadName();
			m_fileTypeProgid = reader.ReadString();
			break;
		case "Flags":
			flag = true;
			reader.ReadName();
			m_flags = reader.ReadString();
			break;
		case "GroupId":
			flag = true;
			reader.ReadName();
			m_groupId = reader.ReadGuid();
			break;
		case "HasFeed":
			flag = true;
			reader.ReadName();
			m_hasFeed = reader.ReadBoolean();
			break;
		case "Hidden":
			flag = true;
			reader.ReadName();
			m_hidden = reader.ReadBoolean();
			break;
		case "IconUrl":
			flag = true;
			reader.ReadName();
			m_iconUrl = reader.ReadString();
			break;
		case "ItemId":
			flag = true;
			reader.ReadName();
			m_itemId = reader.ReadInt32();
			break;
		case "ItemType":
			flag = true;
			reader.ReadName();
			m_itemType = reader.ReadEnum<FollowedItemType>();
			break;
		case "ListId":
			flag = true;
			reader.ReadName();
			m_listId = reader.ReadGuid();
			break;
		case "ParentUrl":
			flag = true;
			reader.ReadName();
			m_parentUrl = reader.ReadString();
			break;
		case "Pinned":
			flag = true;
			reader.ReadName();
			m_pinned = reader.ReadInt32();
			break;
		case "ServerUrlProgid":
			flag = true;
			reader.ReadName();
			m_serverUrlProgid = reader.ReadString();
			break;
		case "SiteId":
			flag = true;
			reader.ReadName();
			m_siteId = reader.ReadGuid();
			break;
		case "Subtype":
			flag = true;
			reader.ReadName();
			m_subtype = reader.ReadInt32();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			m_title = reader.ReadString();
			break;
		case "UniqueId":
			flag = true;
			reader.ReadName();
			m_uniqueId = reader.ReadGuid();
			break;
		case "Url":
			flag = true;
			reader.ReadName();
			m_url = reader.ReadString();
			break;
		case "WebId":
			flag = true;
			reader.ReadName();
			m_webId = reader.ReadGuid();
			break;
		}
		return flag;
	}
}
