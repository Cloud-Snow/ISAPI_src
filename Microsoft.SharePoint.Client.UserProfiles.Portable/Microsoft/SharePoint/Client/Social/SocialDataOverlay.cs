using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialDataOverlay", ValueObject = true, ServerTypeId = "{154bd33e-3bea-40d6-b869-cac54a473fe7}")]
public class SocialDataOverlay : ClientValueObject
{
	private int[] m_actorIndexes;

	private int m_index;

	private int m_length;

	private string m_linkUri;

	private SocialDataOverlayType m_overlayType;

	[Remote]
	public int[] ActorIndexes => m_actorIndexes;

	[Remote]
	public int Index => m_index;

	[Remote]
	public int Length => m_length;

	[Remote]
	public string LinkUri => m_linkUri;

	[Remote]
	public SocialDataOverlayType OverlayType => m_overlayType;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{154bd33e-3bea-40d6-b869-cac54a473fe7}";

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
		writer.WriteAttributeString("Name", "ActorIndexes");
		DataConvert.WriteValueToXmlElement(writer, ActorIndexes, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Index");
		DataConvert.WriteValueToXmlElement(writer, Index, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Length");
		DataConvert.WriteValueToXmlElement(writer, Length, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LinkUri");
		DataConvert.WriteValueToXmlElement(writer, LinkUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "OverlayType");
		DataConvert.WriteValueToXmlElement(writer, OverlayType, serializationContext);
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
		case "ActorIndexes":
			flag = true;
			reader.ReadName();
			m_actorIndexes = reader.ReadInt32Array();
			break;
		case "Index":
			flag = true;
			reader.ReadName();
			m_index = reader.ReadInt32();
			break;
		case "Length":
			flag = true;
			reader.ReadName();
			m_length = reader.ReadInt32();
			break;
		case "LinkUri":
			flag = true;
			reader.ReadName();
			m_linkUri = reader.ReadString();
			break;
		case "OverlayType":
			flag = true;
			reader.ReadName();
			m_overlayType = reader.ReadEnum<SocialDataOverlayType>();
			break;
		}
		return flag;
	}
}
