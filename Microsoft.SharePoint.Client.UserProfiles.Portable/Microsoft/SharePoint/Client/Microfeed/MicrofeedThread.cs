using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedThread", ValueObject = true, ServerTypeId = "{17f3cd67-1bf6-42c3-992b-abfab74ed3ac}")]
public sealed class MicrofeedThread : ClientValueObject
{
	private bool m_canFollowUp;

	private bool m_canHaveAttachments;

	private bool m_canLike;

	private bool m_canReply;

	private IList<MicrofeedDataLink> m_dataLinks;

	private long m_definitionId;

	private string m_definitionName;

	private string m_identifier;

	private bool m_locked;

	private IList<MicroBlogEntity> m_microfeedEntities;

	private int m_ownerIndex;

	private MicrofeedPost m_refReply;

	private MicrofeedPost m_refRoot;

	private bool m_renderPostAuthorImage;

	private MicrofeedPostCollection m_replies;

	private int m_replyCount;

	private MicrofeedPost m_rootPost;

	private bool m_smallImageSizePreferred;

	private MicrofeedStatusCode m_status;

	[Remote]
	public bool CanFollowUp => m_canFollowUp;

	[Remote]
	public bool CanHaveAttachments => m_canHaveAttachments;

	[Remote]
	public bool CanLike => m_canLike;

	[Remote]
	public bool CanReply => m_canReply;

	[Remote]
	public IList<MicrofeedDataLink> DataLinks => m_dataLinks;

	[Remote]
	public long DefinitionId => m_definitionId;

	[Remote]
	public string DefinitionName => m_definitionName;

	[Remote]
	public string Identifier => m_identifier;

	[Remote]
	public bool Locked => m_locked;

	[Remote]
	public IList<MicroBlogEntity> MicrofeedEntities => m_microfeedEntities;

	[Remote]
	public int OwnerIndex => m_ownerIndex;

	[Remote]
	public MicrofeedPost RefReply => m_refReply;

	[Remote]
	public MicrofeedPost RefRoot => m_refRoot;

	[Remote]
	public bool RenderPostAuthorImage => m_renderPostAuthorImage;

	[Remote]
	public MicrofeedPostCollection Replies => m_replies;

	[Remote]
	public int ReplyCount => m_replyCount;

	[Remote]
	public MicrofeedPost RootPost => m_rootPost;

	[Remote]
	public bool SmallImageSizePreferred => m_smallImageSizePreferred;

	[Remote]
	public MicrofeedStatusCode Status => m_status;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{17f3cd67-1bf6-42c3-992b-abfab74ed3ac}";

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
		writer.WriteAttributeString("Name", "CanReply");
		DataConvert.WriteValueToXmlElement(writer, CanReply, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DataLinks");
		DataConvert.WriteValueToXmlElement(writer, DataLinks, serializationContext);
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
		writer.WriteAttributeString("Name", "Identifier");
		DataConvert.WriteValueToXmlElement(writer, Identifier, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Locked");
		DataConvert.WriteValueToXmlElement(writer, Locked, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "MicrofeedEntities");
		DataConvert.WriteValueToXmlElement(writer, MicrofeedEntities, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "OwnerIndex");
		DataConvert.WriteValueToXmlElement(writer, OwnerIndex, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RefReply");
		DataConvert.WriteValueToXmlElement(writer, RefReply, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RefRoot");
		DataConvert.WriteValueToXmlElement(writer, RefRoot, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RenderPostAuthorImage");
		DataConvert.WriteValueToXmlElement(writer, RenderPostAuthorImage, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Replies");
		DataConvert.WriteValueToXmlElement(writer, Replies, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ReplyCount");
		DataConvert.WriteValueToXmlElement(writer, ReplyCount, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RootPost");
		DataConvert.WriteValueToXmlElement(writer, RootPost, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SmallImageSizePreferred");
		DataConvert.WriteValueToXmlElement(writer, SmallImageSizePreferred, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Status");
		DataConvert.WriteValueToXmlElement(writer, Status, serializationContext);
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
		case "CanReply":
			flag = true;
			reader.ReadName();
			m_canReply = reader.ReadBoolean();
			break;
		case "DataLinks":
			flag = true;
			reader.ReadName();
			m_dataLinks = reader.ReadList<MicrofeedDataLink>();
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
		case "Identifier":
			flag = true;
			reader.ReadName();
			m_identifier = reader.ReadString();
			break;
		case "Locked":
			flag = true;
			reader.ReadName();
			m_locked = reader.ReadBoolean();
			break;
		case "MicrofeedEntities":
			flag = true;
			reader.ReadName();
			m_microfeedEntities = reader.ReadList<MicroBlogEntity>();
			break;
		case "OwnerIndex":
			flag = true;
			reader.ReadName();
			m_ownerIndex = reader.ReadInt32();
			break;
		case "RefReply":
			flag = true;
			reader.ReadName();
			m_refReply = reader.Read<MicrofeedPost>();
			break;
		case "RefRoot":
			flag = true;
			reader.ReadName();
			m_refRoot = reader.Read<MicrofeedPost>();
			break;
		case "RenderPostAuthorImage":
			flag = true;
			reader.ReadName();
			m_renderPostAuthorImage = reader.ReadBoolean();
			break;
		case "Replies":
			flag = true;
			reader.ReadName();
			m_replies = reader.Read<MicrofeedPostCollection>();
			break;
		case "ReplyCount":
			flag = true;
			reader.ReadName();
			m_replyCount = reader.ReadInt32();
			break;
		case "RootPost":
			flag = true;
			reader.ReadName();
			m_rootPost = reader.Read<MicrofeedPost>();
			break;
		case "SmallImageSizePreferred":
			flag = true;
			reader.ReadName();
			m_smallImageSizePreferred = reader.ReadBoolean();
			break;
		case "Status":
			flag = true;
			reader.ReadName();
			m_status = reader.ReadEnum<MicrofeedStatusCode>();
			break;
		}
		return flag;
	}
}
