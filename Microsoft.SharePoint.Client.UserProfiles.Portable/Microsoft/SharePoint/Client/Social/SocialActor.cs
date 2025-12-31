using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialActor", ValueObject = true, ServerTypeId = "{a9a8b6cf-b696-4dbc-bd62-b78d45149eb1}")]
public class SocialActor : ClientValueObject
{
	private string m_accountName;

	private SocialActorType m_actorType;

	private bool m_canFollow;

	private string m_contentUri;

	private string m_emailAddress;

	private string m_followedContentUri;

	private string m_id;

	private string m_imageUri;

	private bool m_isFollowed;

	private string m_libraryUri;

	private string m_name;

	private string m_personalSiteUri;

	private SocialStatusCode m_status;

	private string m_statusText;

	private Guid m_tagGuid;

	private string m_title;

	private string m_uri;

	[Remote]
	public string AccountName => m_accountName;

	[Remote]
	public SocialActorType ActorType => m_actorType;

	[Remote]
	public bool CanFollow => m_canFollow;

	[Remote]
	public string ContentUri => m_contentUri;

	[Remote]
	public string EmailAddress => m_emailAddress;

	[Remote]
	public string FollowedContentUri => m_followedContentUri;

	[Remote]
	public string Id => m_id;

	[Remote]
	public string ImageUri => m_imageUri;

	[Remote]
	public bool IsFollowed => m_isFollowed;

	[Remote]
	public string LibraryUri => m_libraryUri;

	[Remote]
	public string Name => m_name;

	[Remote]
	public string PersonalSiteUri => m_personalSiteUri;

	[Remote]
	public SocialStatusCode Status => m_status;

	[Remote]
	public string StatusText => m_statusText;

	[Remote]
	public Guid TagGuid => m_tagGuid;

	[Remote]
	public string Title => m_title;

	[Remote]
	public string Uri => m_uri;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{a9a8b6cf-b696-4dbc-bd62-b78d45149eb1}";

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
		writer.WriteAttributeString("Name", "AccountName");
		DataConvert.WriteValueToXmlElement(writer, AccountName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ActorType");
		DataConvert.WriteValueToXmlElement(writer, ActorType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CanFollow");
		DataConvert.WriteValueToXmlElement(writer, CanFollow, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ContentUri");
		DataConvert.WriteValueToXmlElement(writer, ContentUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "EmailAddress");
		DataConvert.WriteValueToXmlElement(writer, EmailAddress, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "FollowedContentUri");
		DataConvert.WriteValueToXmlElement(writer, FollowedContentUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ImageUri");
		DataConvert.WriteValueToXmlElement(writer, ImageUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsFollowed");
		DataConvert.WriteValueToXmlElement(writer, IsFollowed, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LibraryUri");
		DataConvert.WriteValueToXmlElement(writer, LibraryUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PersonalSiteUri");
		DataConvert.WriteValueToXmlElement(writer, PersonalSiteUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Status");
		DataConvert.WriteValueToXmlElement(writer, Status, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "StatusText");
		DataConvert.WriteValueToXmlElement(writer, StatusText, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TagGuid");
		DataConvert.WriteValueToXmlElement(writer, TagGuid, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Title");
		DataConvert.WriteValueToXmlElement(writer, Title, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Uri");
		DataConvert.WriteValueToXmlElement(writer, Uri, serializationContext);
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
		case "AccountName":
			flag = true;
			reader.ReadName();
			m_accountName = reader.ReadString();
			break;
		case "ActorType":
			flag = true;
			reader.ReadName();
			m_actorType = reader.ReadEnum<SocialActorType>();
			break;
		case "CanFollow":
			flag = true;
			reader.ReadName();
			m_canFollow = reader.ReadBoolean();
			break;
		case "ContentUri":
			flag = true;
			reader.ReadName();
			m_contentUri = reader.ReadString();
			break;
		case "EmailAddress":
			flag = true;
			reader.ReadName();
			m_emailAddress = reader.ReadString();
			break;
		case "FollowedContentUri":
			flag = true;
			reader.ReadName();
			m_followedContentUri = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			m_id = reader.ReadString();
			break;
		case "ImageUri":
			flag = true;
			reader.ReadName();
			m_imageUri = reader.ReadString();
			break;
		case "IsFollowed":
			flag = true;
			reader.ReadName();
			m_isFollowed = reader.ReadBoolean();
			break;
		case "LibraryUri":
			flag = true;
			reader.ReadName();
			m_libraryUri = reader.ReadString();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		case "PersonalSiteUri":
			flag = true;
			reader.ReadName();
			m_personalSiteUri = reader.ReadString();
			break;
		case "Status":
			flag = true;
			reader.ReadName();
			m_status = reader.ReadEnum<SocialStatusCode>();
			break;
		case "StatusText":
			flag = true;
			reader.ReadName();
			m_statusText = reader.ReadString();
			break;
		case "TagGuid":
			flag = true;
			reader.ReadName();
			m_tagGuid = reader.ReadGuid();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			m_title = reader.ReadString();
			break;
		case "Uri":
			flag = true;
			reader.ReadName();
			m_uri = reader.ReadString();
			break;
		}
		return flag;
	}
}
