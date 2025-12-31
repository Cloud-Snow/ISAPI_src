using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.HashTag", ValueObject = true, ServerTypeId = "{e9fc287a-1508-4d29-b69f-1806fb0c916d}")]
public class HashTag : ClientValueObject
{
	private string m_name;

	private uint m_useCount;

	[Remote]
	public string Name => m_name;

	[Remote]
	public uint UseCount => m_useCount;

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{e9fc287a-1508-4d29-b69f-1806fb0c916d}";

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
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "UseCount");
		DataConvert.WriteValueToXmlElement(writer, UseCount, serializationContext);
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
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		case "UseCount":
			flag = true;
			reader.ReadName();
			m_useCount = reader.ReadUInt32();
			break;
		}
		return flag;
	}
}
