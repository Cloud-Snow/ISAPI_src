using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedPostDefinition", ValueObject = true, ServerTypeId = "{10a05d41-c862-4394-a454-4624419b2d59}")]
public class MicrofeedPostDefinition : ClientValueObject
{
	private bool m_canDelete;

	private bool m_canFollowUp;

	private bool m_canHaveAttachments;

	private bool m_canLike;

	private bool m_canLock;

	private bool m_canReply;

	private DateTime m_creationTime;

	private long m_definitionId;

	private string m_definitionName;

	private int m_definitionVersion;

	private bool m_enablePeopleList;

	private bool m_isDefault;

	private bool m_isEnabled;

	private bool m_isNotification;

	private bool m_isPrivate;

	private bool m_isUserPost;

	private DateTime m_lastUpdateTime;

	private Guid m_partitionId;

	private bool m_persistToCache;

	private bool m_persistToPrivateFolder;

	private bool m_persistToPublishedFeed;

	private string m_referenceLikePostName;

	private string m_referenceMentionPostName;

	private string m_referenceReplyPostName;

	private bool m_renderPostAuthorImage;

	private string m_resourceFileName;

	private bool m_securityTrimContentUrl;

	private bool m_smallImageSizePreferred;

	[Remote]
	public bool CanDelete
	{
		get
		{
			return m_canDelete;
		}
		set
		{
			m_canDelete = value;
		}
	}

	[Remote]
	public bool CanFollowUp
	{
		get
		{
			return m_canFollowUp;
		}
		set
		{
			m_canFollowUp = value;
		}
	}

	[Remote]
	public bool CanHaveAttachments
	{
		get
		{
			return m_canHaveAttachments;
		}
		set
		{
			m_canHaveAttachments = value;
		}
	}

	[Remote]
	public bool CanLike
	{
		get
		{
			return m_canLike;
		}
		set
		{
			m_canLike = value;
		}
	}

	[Remote]
	public bool CanLock
	{
		get
		{
			return m_canLock;
		}
		set
		{
			m_canLock = value;
		}
	}

	[Remote]
	public bool CanReply
	{
		get
		{
			return m_canReply;
		}
		set
		{
			m_canReply = value;
		}
	}

	[Remote]
	public DateTime CreationTime => m_creationTime;

	[Remote]
	public long DefinitionId => m_definitionId;

	[Remote]
	public string DefinitionName => m_definitionName;

	[Remote]
	public int DefinitionVersion
	{
		get
		{
			return m_definitionVersion;
		}
		set
		{
			m_definitionVersion = value;
		}
	}

	[Remote]
	public bool EnablePeopleList
	{
		get
		{
			return m_enablePeopleList;
		}
		set
		{
			m_enablePeopleList = value;
		}
	}

	[Remote]
	public bool IsDefault => m_isDefault;

	[Remote]
	public bool IsEnabled
	{
		get
		{
			return m_isEnabled;
		}
		set
		{
			m_isEnabled = value;
		}
	}

	[Remote]
	public bool IsNotification
	{
		get
		{
			return m_isNotification;
		}
		set
		{
			m_isNotification = value;
		}
	}

	[Remote]
	public bool IsPrivate
	{
		get
		{
			return m_isPrivate;
		}
		set
		{
			m_isPrivate = value;
		}
	}

	[Remote]
	public bool IsUserPost
	{
		get
		{
			return m_isUserPost;
		}
		set
		{
			m_isUserPost = value;
		}
	}

	[Remote]
	public DateTime LastUpdateTime => m_lastUpdateTime;

	[Remote]
	public Guid PartitionId => m_partitionId;

	[Remote]
	public bool PersistToCache
	{
		get
		{
			return m_persistToCache;
		}
		set
		{
			m_persistToCache = value;
		}
	}

	[Remote]
	public bool PersistToPrivateFolder
	{
		get
		{
			return m_persistToPrivateFolder;
		}
		set
		{
			m_persistToPrivateFolder = value;
		}
	}

	[Remote]
	public bool PersistToPublishedFeed
	{
		get
		{
			return m_persistToPublishedFeed;
		}
		set
		{
			m_persistToPublishedFeed = value;
		}
	}

	[Remote]
	public string ReferenceLikePostName
	{
		get
		{
			return m_referenceLikePostName;
		}
		set
		{
			m_referenceLikePostName = value;
		}
	}

	[Remote]
	public string ReferenceMentionPostName
	{
		get
		{
			return m_referenceMentionPostName;
		}
		set
		{
			m_referenceMentionPostName = value;
		}
	}

	[Remote]
	public string ReferenceReplyPostName
	{
		get
		{
			return m_referenceReplyPostName;
		}
		set
		{
			m_referenceReplyPostName = value;
		}
	}

	[Remote]
	public bool RenderPostAuthorImage
	{
		get
		{
			return m_renderPostAuthorImage;
		}
		set
		{
			m_renderPostAuthorImage = value;
		}
	}

	[Remote]
	public string ResourceFileName
	{
		get
		{
			return m_resourceFileName;
		}
		set
		{
			m_resourceFileName = value;
		}
	}

	[Remote]
	public bool SecurityTrimContentUrl
	{
		get
		{
			return m_securityTrimContentUrl;
		}
		set
		{
			m_securityTrimContentUrl = value;
		}
	}

	[Remote]
	public bool SmallImageSizePreferred
	{
		get
		{
			return m_smallImageSizePreferred;
		}
		set
		{
			m_smallImageSizePreferred = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{10a05d41-c862-4394-a454-4624419b2d59}";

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
		writer.WriteAttributeString("Name", "CanDelete");
		DataConvert.WriteValueToXmlElement(writer, CanDelete, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CanFollowUp");
		DataConvert.WriteValueToXmlElement(writer, CanFollowUp, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CanHaveAttachments");
		DataConvert.WriteValueToXmlElement(writer, CanHaveAttachments, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CanLike");
		DataConvert.WriteValueToXmlElement(writer, CanLike, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CanLock");
		DataConvert.WriteValueToXmlElement(writer, CanLock, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CanReply");
		DataConvert.WriteValueToXmlElement(writer, CanReply, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CreationTime");
		DataConvert.WriteValueToXmlElement(writer, CreationTime, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DefinitionId");
		DataConvert.WriteValueToXmlElement(writer, DefinitionId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DefinitionName");
		DataConvert.WriteValueToXmlElement(writer, DefinitionName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DefinitionVersion");
		DataConvert.WriteValueToXmlElement(writer, DefinitionVersion, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "EnablePeopleList");
		DataConvert.WriteValueToXmlElement(writer, EnablePeopleList, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsDefault");
		DataConvert.WriteValueToXmlElement(writer, IsDefault, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsEnabled");
		DataConvert.WriteValueToXmlElement(writer, IsEnabled, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsNotification");
		DataConvert.WriteValueToXmlElement(writer, IsNotification, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsPrivate");
		DataConvert.WriteValueToXmlElement(writer, IsPrivate, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsUserPost");
		DataConvert.WriteValueToXmlElement(writer, IsUserPost, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LastUpdateTime");
		DataConvert.WriteValueToXmlElement(writer, LastUpdateTime, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PartitionId");
		DataConvert.WriteValueToXmlElement(writer, PartitionId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PersistToCache");
		DataConvert.WriteValueToXmlElement(writer, PersistToCache, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PersistToPrivateFolder");
		DataConvert.WriteValueToXmlElement(writer, PersistToPrivateFolder, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PersistToPublishedFeed");
		DataConvert.WriteValueToXmlElement(writer, PersistToPublishedFeed, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ReferenceLikePostName");
		DataConvert.WriteValueToXmlElement(writer, ReferenceLikePostName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ReferenceMentionPostName");
		DataConvert.WriteValueToXmlElement(writer, ReferenceMentionPostName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ReferenceReplyPostName");
		DataConvert.WriteValueToXmlElement(writer, ReferenceReplyPostName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RenderPostAuthorImage");
		DataConvert.WriteValueToXmlElement(writer, RenderPostAuthorImage, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ResourceFileName");
		DataConvert.WriteValueToXmlElement(writer, ResourceFileName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SecurityTrimContentUrl");
		DataConvert.WriteValueToXmlElement(writer, SecurityTrimContentUrl, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SmallImageSizePreferred");
		DataConvert.WriteValueToXmlElement(writer, SmallImageSizePreferred, serializationContext);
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
		case "CanDelete":
			flag = true;
			reader.ReadName();
			m_canDelete = reader.ReadBoolean();
			break;
		case "CanFollowUp":
			flag = true;
			reader.ReadName();
			m_canFollowUp = reader.ReadBoolean();
			break;
		case "CanHaveAttachments":
			flag = true;
			reader.ReadName();
			m_canHaveAttachments = reader.ReadBoolean();
			break;
		case "CanLike":
			flag = true;
			reader.ReadName();
			m_canLike = reader.ReadBoolean();
			break;
		case "CanLock":
			flag = true;
			reader.ReadName();
			m_canLock = reader.ReadBoolean();
			break;
		case "CanReply":
			flag = true;
			reader.ReadName();
			m_canReply = reader.ReadBoolean();
			break;
		case "CreationTime":
			flag = true;
			reader.ReadName();
			m_creationTime = reader.ReadDateTime();
			break;
		case "DefinitionId":
			flag = true;
			reader.ReadName();
			m_definitionId = reader.ReadInt64();
			break;
		case "DefinitionName":
			flag = true;
			reader.ReadName();
			m_definitionName = reader.ReadString();
			break;
		case "DefinitionVersion":
			flag = true;
			reader.ReadName();
			m_definitionVersion = reader.ReadInt32();
			break;
		case "EnablePeopleList":
			flag = true;
			reader.ReadName();
			m_enablePeopleList = reader.ReadBoolean();
			break;
		case "IsDefault":
			flag = true;
			reader.ReadName();
			m_isDefault = reader.ReadBoolean();
			break;
		case "IsEnabled":
			flag = true;
			reader.ReadName();
			m_isEnabled = reader.ReadBoolean();
			break;
		case "IsNotification":
			flag = true;
			reader.ReadName();
			m_isNotification = reader.ReadBoolean();
			break;
		case "IsPrivate":
			flag = true;
			reader.ReadName();
			m_isPrivate = reader.ReadBoolean();
			break;
		case "IsUserPost":
			flag = true;
			reader.ReadName();
			m_isUserPost = reader.ReadBoolean();
			break;
		case "LastUpdateTime":
			flag = true;
			reader.ReadName();
			m_lastUpdateTime = reader.ReadDateTime();
			break;
		case "PartitionId":
			flag = true;
			reader.ReadName();
			m_partitionId = reader.ReadGuid();
			break;
		case "PersistToCache":
			flag = true;
			reader.ReadName();
			m_persistToCache = reader.ReadBoolean();
			break;
		case "PersistToPrivateFolder":
			flag = true;
			reader.ReadName();
			m_persistToPrivateFolder = reader.ReadBoolean();
			break;
		case "PersistToPublishedFeed":
			flag = true;
			reader.ReadName();
			m_persistToPublishedFeed = reader.ReadBoolean();
			break;
		case "ReferenceLikePostName":
			flag = true;
			reader.ReadName();
			m_referenceLikePostName = reader.ReadString();
			break;
		case "ReferenceMentionPostName":
			flag = true;
			reader.ReadName();
			m_referenceMentionPostName = reader.ReadString();
			break;
		case "ReferenceReplyPostName":
			flag = true;
			reader.ReadName();
			m_referenceReplyPostName = reader.ReadString();
			break;
		case "RenderPostAuthorImage":
			flag = true;
			reader.ReadName();
			m_renderPostAuthorImage = reader.ReadBoolean();
			break;
		case "ResourceFileName":
			flag = true;
			reader.ReadName();
			m_resourceFileName = reader.ReadString();
			break;
		case "SecurityTrimContentUrl":
			flag = true;
			reader.ReadName();
			m_securityTrimContentUrl = reader.ReadBoolean();
			break;
		case "SmallImageSizePreferred":
			flag = true;
			reader.ReadName();
			m_smallImageSizePreferred = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}
