using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicroBlogEntity", ValueObject = true, ServerTypeId = "{cba4e400-5969-4c8d-9dc8-9210a99a9003}")]
public sealed class MicroBlogEntity : ClientValueObject
{
	private string m_accountName;

	private bool m_canFollow;

	private string m_description;

	private string m_displayName;

	private string m_email;

	private MicroBlogEntityType m_entityType;

	private string m_entityURI;

	private string m_followedContentURI;

	private string m_identifier;

	private bool m_isFollowedByMe;

	private string m_latestPost;

	private string m_libraryName;

	private string m_libraryUri;

	private string m_personalURI;

	private string m_pictureURI;

	private MicrofeedStatusCode m_status;

	private string m_title;

	[Remote]
	public string AccountName => m_accountName;

	[Remote]
	public bool CanFollow => m_canFollow;

	[Remote]
	public string Description => m_description;

	[Remote]
	public string DisplayName => m_displayName;

	[Remote]
	public string Email => m_email;

	[Remote]
	public MicroBlogEntityType EntityType => m_entityType;

	[Remote]
	public string EntityURI => m_entityURI;

	[Remote]
	public string FollowedContentURI => m_followedContentURI;

	[Remote]
	public string Identifier => m_identifier;

	[Remote]
	public bool IsFollowedByMe => m_isFollowedByMe;

	[Remote]
	public string LatestPost => m_latestPost;

	[Remote]
	public string LibraryName => m_libraryName;

	[Remote]
	public string LibraryUri => m_libraryUri;

	[Remote]
	public string PersonalURI => m_personalURI;

	[Remote]
	public string PictureURI => m_pictureURI;

	[Remote]
	public MicrofeedStatusCode Status => m_status;

	[Remote]
	public string Title => m_title;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{cba4e400-5969-4c8d-9dc8-9210a99a9003}";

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
		writer.WriteAttributeString("Name", "CanFollow");
		DataConvert.WriteValueToXmlElement(writer, CanFollow, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Description");
		DataConvert.WriteValueToXmlElement(writer, Description, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DisplayName");
		DataConvert.WriteValueToXmlElement(writer, DisplayName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Email");
		DataConvert.WriteValueToXmlElement(writer, Email, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "EntityType");
		DataConvert.WriteValueToXmlElement(writer, EntityType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "EntityURI");
		DataConvert.WriteValueToXmlElement(writer, EntityURI, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "FollowedContentURI");
		DataConvert.WriteValueToXmlElement(writer, FollowedContentURI, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Identifier");
		DataConvert.WriteValueToXmlElement(writer, Identifier, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsFollowedByMe");
		DataConvert.WriteValueToXmlElement(writer, IsFollowedByMe, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LatestPost");
		DataConvert.WriteValueToXmlElement(writer, LatestPost, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LibraryName");
		DataConvert.WriteValueToXmlElement(writer, LibraryName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LibraryUri");
		DataConvert.WriteValueToXmlElement(writer, LibraryUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PersonalURI");
		DataConvert.WriteValueToXmlElement(writer, PersonalURI, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PictureURI");
		DataConvert.WriteValueToXmlElement(writer, PictureURI, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Status");
		DataConvert.WriteValueToXmlElement(writer, Status, serializationContext);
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
		case "AccountName":
			flag = true;
			reader.ReadName();
			m_accountName = reader.ReadString();
			break;
		case "CanFollow":
			flag = true;
			reader.ReadName();
			m_canFollow = reader.ReadBoolean();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			m_description = reader.ReadString();
			break;
		case "DisplayName":
			flag = true;
			reader.ReadName();
			m_displayName = reader.ReadString();
			break;
		case "Email":
			flag = true;
			reader.ReadName();
			m_email = reader.ReadString();
			break;
		case "EntityType":
			flag = true;
			reader.ReadName();
			m_entityType = reader.ReadEnum<MicroBlogEntityType>();
			break;
		case "EntityURI":
			flag = true;
			reader.ReadName();
			m_entityURI = reader.ReadString();
			break;
		case "FollowedContentURI":
			flag = true;
			reader.ReadName();
			m_followedContentURI = reader.ReadString();
			break;
		case "Identifier":
			flag = true;
			reader.ReadName();
			m_identifier = reader.ReadString();
			break;
		case "IsFollowedByMe":
			flag = true;
			reader.ReadName();
			m_isFollowedByMe = reader.ReadBoolean();
			break;
		case "LatestPost":
			flag = true;
			reader.ReadName();
			m_latestPost = reader.ReadString();
			break;
		case "LibraryName":
			flag = true;
			reader.ReadName();
			m_libraryName = reader.ReadString();
			break;
		case "LibraryUri":
			flag = true;
			reader.ReadName();
			m_libraryUri = reader.ReadString();
			break;
		case "PersonalURI":
			flag = true;
			reader.ReadName();
			m_personalURI = reader.ReadString();
			break;
		case "PictureURI":
			flag = true;
			reader.ReadName();
			m_pictureURI = reader.ReadString();
			break;
		case "Status":
			flag = true;
			reader.ReadName();
			m_status = reader.ReadEnum<MicrofeedStatusCode>();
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
