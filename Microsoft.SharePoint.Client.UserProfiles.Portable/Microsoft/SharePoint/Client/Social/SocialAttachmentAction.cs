using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialAttachmentAction", ValueObject = true, ServerTypeId = "{cc022f3a-bf54-45ec-b6e9-8e2cdd9d0924}")]
public class SocialAttachmentAction : ClientValueObject
{
	private SocialAttachmentActionKind m_actionKind;

	private string m_actionUri;

	private uint m_height;

	private uint m_width;

	[Remote]
	public SocialAttachmentActionKind ActionKind
	{
		get
		{
			return m_actionKind;
		}
		set
		{
			m_actionKind = value;
		}
	}

	[Remote]
	public string ActionUri
	{
		get
		{
			return m_actionUri;
		}
		set
		{
			m_actionUri = value;
		}
	}

	[Remote]
	public uint Height
	{
		get
		{
			return m_height;
		}
		set
		{
			m_height = value;
		}
	}

	[Remote]
	public uint Width
	{
		get
		{
			return m_width;
		}
		set
		{
			m_width = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{cc022f3a-bf54-45ec-b6e9-8e2cdd9d0924}";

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
		writer.WriteAttributeString("Name", "ActionKind");
		DataConvert.WriteValueToXmlElement(writer, ActionKind, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ActionUri");
		DataConvert.WriteValueToXmlElement(writer, ActionUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Height");
		DataConvert.WriteValueToXmlElement(writer, Height, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Width");
		DataConvert.WriteValueToXmlElement(writer, Width, serializationContext);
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
		case "ActionKind":
			flag = true;
			reader.ReadName();
			m_actionKind = reader.ReadEnum<SocialAttachmentActionKind>();
			break;
		case "ActionUri":
			flag = true;
			reader.ReadName();
			m_actionUri = reader.ReadString();
			break;
		case "Height":
			flag = true;
			reader.ReadName();
			m_height = reader.ReadUInt32();
			break;
		case "Width":
			flag = true;
			reader.ReadName();
			m_width = reader.ReadUInt32();
			break;
		}
		return flag;
	}
}
