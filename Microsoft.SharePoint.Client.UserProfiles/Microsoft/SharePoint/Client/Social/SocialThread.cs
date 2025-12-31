using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialThread", ValueObject = true, ServerTypeId = "{2219e58b-dddf-4d04-8f7b-171151704cc1}")]
public class SocialThread : ClientValueObject
{
	private SocialActor[] m_actors;

	private SocialThreadAttributes m_attributes;

	private string m_id;

	private int m_ownerIndex;

	private string m_permalink;

	private SocialPostReference m_postReference;

	private SocialPost[] m_replies;

	private SocialPost m_rootPost;

	private SocialStatusCode m_status;

	private SocialThreadType m_threadType;

	private int m_totalReplyCount;

	[Remote]
	public SocialActor[] Actors => m_actors;

	[Remote]
	public SocialThreadAttributes Attributes => m_attributes;

	[Remote]
	public string Id => m_id;

	[Remote]
	public int OwnerIndex => m_ownerIndex;

	[Remote]
	public string Permalink => m_permalink;

	[Remote]
	public SocialPostReference PostReference => m_postReference;

	[Remote]
	public SocialPost[] Replies => m_replies;

	[Remote]
	public SocialPost RootPost => m_rootPost;

	[Remote]
	public SocialStatusCode Status => m_status;

	[Remote]
	public SocialThreadType ThreadType => m_threadType;

	[Remote]
	public int TotalReplyCount => m_totalReplyCount;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{2219e58b-dddf-4d04-8f7b-171151704cc1}";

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
		writer.WriteAttributeString("Name", "Actors");
		DataConvert.WriteValueToXmlElement(writer, Actors, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Attributes");
		DataConvert.WriteValueToXmlElement(writer, Attributes, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "OwnerIndex");
		DataConvert.WriteValueToXmlElement(writer, OwnerIndex, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Permalink");
		DataConvert.WriteValueToXmlElement(writer, Permalink, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PostReference");
		DataConvert.WriteValueToXmlElement(writer, PostReference, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Replies");
		DataConvert.WriteValueToXmlElement(writer, Replies, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RootPost");
		DataConvert.WriteValueToXmlElement(writer, RootPost, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Status");
		DataConvert.WriteValueToXmlElement(writer, Status, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ThreadType");
		DataConvert.WriteValueToXmlElement(writer, ThreadType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TotalReplyCount");
		DataConvert.WriteValueToXmlElement(writer, TotalReplyCount, serializationContext);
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
		case "Actors":
			flag = true;
			reader.ReadName();
			m_actors = reader.ReadArray<SocialActor>();
			break;
		case "Attributes":
			flag = true;
			reader.ReadName();
			m_attributes = reader.ReadEnum<SocialThreadAttributes>();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			m_id = reader.ReadString();
			break;
		case "OwnerIndex":
			flag = true;
			reader.ReadName();
			m_ownerIndex = reader.ReadInt32();
			break;
		case "Permalink":
			flag = true;
			reader.ReadName();
			m_permalink = reader.ReadString();
			break;
		case "PostReference":
			flag = true;
			reader.ReadName();
			m_postReference = reader.Read<SocialPostReference>();
			break;
		case "Replies":
			flag = true;
			reader.ReadName();
			m_replies = reader.ReadArray<SocialPost>();
			break;
		case "RootPost":
			flag = true;
			reader.ReadName();
			m_rootPost = reader.Read<SocialPost>();
			break;
		case "Status":
			flag = true;
			reader.ReadName();
			m_status = reader.ReadEnum<SocialStatusCode>();
			break;
		case "ThreadType":
			flag = true;
			reader.ReadName();
			m_threadType = reader.ReadEnum<SocialThreadType>();
			break;
		case "TotalReplyCount":
			flag = true;
			reader.ReadName();
			m_totalReplyCount = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
