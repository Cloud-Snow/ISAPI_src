using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialPostActorInfo", ValueObject = true, ServerTypeId = "{255e9b47-c24c-414e-9ecc-23e42cc7042b}")]
public class SocialPostActorInfo : ClientValueObject
{
	private bool m_includesCurrentUser;

	private int[] m_indexes;

	private int m_totalCount;

	[Remote]
	public bool IncludesCurrentUser => m_includesCurrentUser;

	[Remote]
	public int[] Indexes => m_indexes;

	[Remote]
	public int TotalCount => m_totalCount;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{255e9b47-c24c-414e-9ecc-23e42cc7042b}";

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
		writer.WriteAttributeString("Name", "IncludesCurrentUser");
		DataConvert.WriteValueToXmlElement(writer, IncludesCurrentUser, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Indexes");
		DataConvert.WriteValueToXmlElement(writer, Indexes, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TotalCount");
		DataConvert.WriteValueToXmlElement(writer, TotalCount, serializationContext);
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
		case "IncludesCurrentUser":
			flag = true;
			reader.ReadName();
			m_includesCurrentUser = reader.ReadBoolean();
			break;
		case "Indexes":
			flag = true;
			reader.ReadName();
			m_indexes = reader.ReadInt32Array();
			break;
		case "TotalCount":
			flag = true;
			reader.ReadName();
			m_totalCount = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
