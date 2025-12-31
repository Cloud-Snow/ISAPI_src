using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.DesignPackageInfo", ValueObject = true, ServerTypeId = "{5332b37d-a6d1-4231-83cd-d7dd274540b7}")]
public class DesignPackageInfo : ClientValueObject
{
	private int m_majorVersion;

	private int m_minorVersion;

	private Guid m_packageGuid;

	private string m_packageName;

	[Remote]
	public int MajorVersion
	{
		get
		{
			return m_majorVersion;
		}
		set
		{
			m_majorVersion = value;
		}
	}

	[Remote]
	public int MinorVersion
	{
		get
		{
			return m_minorVersion;
		}
		set
		{
			m_minorVersion = value;
		}
	}

	[Remote]
	public Guid PackageGuid
	{
		get
		{
			return m_packageGuid;
		}
		set
		{
			m_packageGuid = value;
		}
	}

	[Remote]
	public string PackageName
	{
		get
		{
			return m_packageName;
		}
		set
		{
			m_packageName = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{5332b37d-a6d1-4231-83cd-d7dd274540b7}";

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
		writer.WriteAttributeString("Name", "MajorVersion");
		DataConvert.WriteValueToXmlElement(writer, MajorVersion, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "MinorVersion");
		DataConvert.WriteValueToXmlElement(writer, MinorVersion, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PackageGuid");
		DataConvert.WriteValueToXmlElement(writer, PackageGuid, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PackageName");
		DataConvert.WriteValueToXmlElement(writer, PackageName, serializationContext);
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
		case "MajorVersion":
			flag = true;
			reader.ReadName();
			m_majorVersion = reader.ReadInt32();
			break;
		case "MinorVersion":
			flag = true;
			reader.ReadName();
			m_minorVersion = reader.ReadInt32();
			break;
		case "PackageGuid":
			flag = true;
			reader.ReadName();
			m_packageGuid = reader.ReadGuid();
			break;
		case "PackageName":
			flag = true;
			reader.ReadName();
			m_packageName = reader.ReadString();
			break;
		}
		return flag;
	}
}
