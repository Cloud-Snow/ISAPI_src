using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialPostReference", ValueObject = true, ServerTypeId = "{5952a7be-5ef5-4246-8760-48544f41eab9}")]
public class SocialPostReference : ClientValueObject
{
	private SocialThread m_digest;

	private SocialPost m_post;

	private string m_threadId;

	private int m_threadOwnerIndex;

	[Remote]
	public SocialThread Digest => m_digest;

	[Remote]
	public SocialPost Post => m_post;

	[Remote]
	public string ThreadId => m_threadId;

	[Remote]
	public int ThreadOwnerIndex => m_threadOwnerIndex;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{5952a7be-5ef5-4246-8760-48544f41eab9}";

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
		writer.WriteAttributeString("Name", "Digest");
		DataConvert.WriteValueToXmlElement(writer, Digest, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Post");
		DataConvert.WriteValueToXmlElement(writer, Post, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ThreadId");
		DataConvert.WriteValueToXmlElement(writer, ThreadId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ThreadOwnerIndex");
		DataConvert.WriteValueToXmlElement(writer, ThreadOwnerIndex, serializationContext);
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
		case "Digest":
			flag = true;
			reader.ReadName();
			m_digest = reader.Read<SocialThread>();
			break;
		case "Post":
			flag = true;
			reader.ReadName();
			m_post = reader.Read<SocialPost>();
			break;
		case "ThreadId":
			flag = true;
			reader.ReadName();
			m_threadId = reader.ReadString();
			break;
		case "ThreadOwnerIndex":
			flag = true;
			reader.ReadName();
			m_threadOwnerIndex = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
