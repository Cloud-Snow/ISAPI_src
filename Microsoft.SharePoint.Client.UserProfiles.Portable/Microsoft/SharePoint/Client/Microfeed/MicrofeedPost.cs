using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedPost", ValueObject = true, ServerTypeId = "{bb37b132-06e5-4888-9a5c-9d9ecd7cc725}")]
public class MicrofeedPost : ClientValueObject
{
	private int m_authorIndex;

	private string m_breadCrumb;

	private bool m_canDelete;

	private bool m_canFollowUp;

	private bool m_canHaveAttachments;

	private bool m_canLike;

	private bool m_canLock;

	private bool m_canReply;

	private string m_content;

	private DateTime m_created;

	private string m_footer;

	private string m_iD;

	private bool m_iLikeIt;

	private IList<int> m_likersList;

	private bool m_locked;

	private MicrofeedLink m_mediaLink;

	private MicroBlogType m_microBlogType;

	private DateTime m_modified;

	private int m_peopleCount;

	private string m_postImageUri;

	private string m_postSource;

	private string m_postSourceUri;

	private string m_referenceID;

	private bool m_renderPostAuthorImage;

	private int m_replyCount;

	private bool m_smallImageSizePreferred;

	private string m_title;

	[Remote]
	public int AuthorIndex => m_authorIndex;

	[Remote]
	public string BreadCrumb => m_breadCrumb;

	[Remote]
	public bool CanDelete => m_canDelete;

	[Remote]
	public bool CanFollowUp => m_canFollowUp;

	[Remote]
	public bool CanHaveAttachments => m_canHaveAttachments;

	[Remote]
	public bool CanLike => m_canLike;

	[Remote]
	public bool CanLock => m_canLock;

	[Remote]
	public bool CanReply => m_canReply;

	[Remote]
	public string Content => m_content;

	[Remote]
	public DateTime Created => m_created;

	[Remote]
	public string Footer => m_footer;

	[Remote]
	public string ID => m_iD;

	[Remote]
	public bool ILikeIt => m_iLikeIt;

	[Remote]
	public IList<int> LikersList => m_likersList;

	[Remote]
	public bool Locked => m_locked;

	[Remote]
	public MicrofeedLink MediaLink => m_mediaLink;

	[Remote]
	public MicroBlogType MicroBlogType => m_microBlogType;

	[Remote]
	public DateTime Modified => m_modified;

	[Remote]
	public int PeopleCount => m_peopleCount;

	[Remote]
	public string PostImageUri => m_postImageUri;

	[Remote]
	public string PostSource => m_postSource;

	[Remote]
	public string PostSourceUri => m_postSourceUri;

	[Remote]
	public string ReferenceID => m_referenceID;

	[Remote]
	public bool RenderPostAuthorImage => m_renderPostAuthorImage;

	[Remote]
	public int ReplyCount => m_replyCount;

	[Remote]
	public bool SmallImageSizePreferred => m_smallImageSizePreferred;

	[Remote]
	public string Title => m_title;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{bb37b132-06e5-4888-9a5c-9d9ecd7cc725}";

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
		writer.WriteAttributeString("Name", "AuthorIndex");
		DataConvert.WriteValueToXmlElement(writer, AuthorIndex, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "BreadCrumb");
		DataConvert.WriteValueToXmlElement(writer, BreadCrumb, serializationContext);
		writer.WriteEndElement();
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
		writer.WriteAttributeString("Name", "Content");
		DataConvert.WriteValueToXmlElement(writer, Content, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Created");
		DataConvert.WriteValueToXmlElement(writer, Created, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Footer");
		DataConvert.WriteValueToXmlElement(writer, Footer, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ID");
		DataConvert.WriteValueToXmlElement(writer, ID, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ILikeIt");
		DataConvert.WriteValueToXmlElement(writer, ILikeIt, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LikersList");
		DataConvert.WriteValueToXmlElement(writer, LikersList, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Locked");
		DataConvert.WriteValueToXmlElement(writer, Locked, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "MediaLink");
		DataConvert.WriteValueToXmlElement(writer, MediaLink, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "MicroBlogType");
		DataConvert.WriteValueToXmlElement(writer, MicroBlogType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Modified");
		DataConvert.WriteValueToXmlElement(writer, Modified, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PeopleCount");
		DataConvert.WriteValueToXmlElement(writer, PeopleCount, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PostImageUri");
		DataConvert.WriteValueToXmlElement(writer, PostImageUri, serializationContext);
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
		writer.WriteAttributeString("Name", "ReferenceID");
		DataConvert.WriteValueToXmlElement(writer, ReferenceID, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RenderPostAuthorImage");
		DataConvert.WriteValueToXmlElement(writer, RenderPostAuthorImage, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ReplyCount");
		DataConvert.WriteValueToXmlElement(writer, ReplyCount, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SmallImageSizePreferred");
		DataConvert.WriteValueToXmlElement(writer, SmallImageSizePreferred, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Title");
		DataConvert.WriteValueToXmlElement(writer, Title, serializationContext);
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
		case "AuthorIndex":
			flag = true;
			reader.ReadName();
			m_authorIndex = reader.ReadInt32();
			break;
		case "BreadCrumb":
			flag = true;
			reader.ReadName();
			m_breadCrumb = reader.ReadString();
			break;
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
		case "Content":
			flag = true;
			reader.ReadName();
			m_content = reader.ReadString();
			break;
		case "Created":
			flag = true;
			reader.ReadName();
			m_created = reader.ReadDateTime();
			break;
		case "Footer":
			flag = true;
			reader.ReadName();
			m_footer = reader.ReadString();
			break;
		case "ID":
			flag = true;
			reader.ReadName();
			m_iD = reader.ReadString();
			break;
		case "ILikeIt":
			flag = true;
			reader.ReadName();
			m_iLikeIt = reader.ReadBoolean();
			break;
		case "LikersList":
			flag = true;
			reader.ReadName();
			m_likersList = reader.ReadList<int>();
			break;
		case "Locked":
			flag = true;
			reader.ReadName();
			m_locked = reader.ReadBoolean();
			break;
		case "MediaLink":
			flag = true;
			reader.ReadName();
			m_mediaLink = reader.Read<MicrofeedLink>();
			break;
		case "MicroBlogType":
			flag = true;
			reader.ReadName();
			m_microBlogType = reader.ReadEnum<MicroBlogType>();
			break;
		case "Modified":
			flag = true;
			reader.ReadName();
			m_modified = reader.ReadDateTime();
			break;
		case "PeopleCount":
			flag = true;
			reader.ReadName();
			m_peopleCount = reader.ReadInt32();
			break;
		case "PostImageUri":
			flag = true;
			reader.ReadName();
			m_postImageUri = reader.ReadString();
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
		case "ReferenceID":
			flag = true;
			reader.ReadName();
			m_referenceID = reader.ReadString();
			break;
		case "RenderPostAuthorImage":
			flag = true;
			reader.ReadName();
			m_renderPostAuthorImage = reader.ReadBoolean();
			break;
		case "ReplyCount":
			flag = true;
			reader.ReadName();
			m_replyCount = reader.ReadInt32();
			break;
		case "SmallImageSizePreferred":
			flag = true;
			reader.ReadName();
			m_smallImageSizePreferred = reader.ReadBoolean();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			m_title = reader.ReadString();
			break;
		}
		return flag;
	}
}
