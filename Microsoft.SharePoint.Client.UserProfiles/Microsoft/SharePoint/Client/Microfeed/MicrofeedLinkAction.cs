using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedLinkAction", ValueObject = true, ServerTypeId = "{b48e3e5d-7b7e-43bf-ad10-49cd766bb6ff}")]
public class MicrofeedLinkAction : ClientValueObject
{
	private string m_actionUri;

	private uint m_height;

	private MicrofeedLinkActionKind m_kind;

	private uint m_width;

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
	public MicrofeedLinkActionKind Kind
	{
		get
		{
			return m_kind;
		}
		set
		{
			m_kind = value;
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
	public override string TypeId => "{b48e3e5d-7b7e-43bf-ad10-49cd766bb6ff}";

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
		writer.WriteAttributeString("Name", "ActionUri");
		DataConvert.WriteValueToXmlElement(writer, ActionUri, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Height");
		DataConvert.WriteValueToXmlElement(writer, Height, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Kind");
		DataConvert.WriteValueToXmlElement(writer, Kind, serializationContext);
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
		case "Kind":
			flag = true;
			reader.ReadName();
			m_kind = reader.ReadEnum<MicrofeedLinkActionKind>();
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
