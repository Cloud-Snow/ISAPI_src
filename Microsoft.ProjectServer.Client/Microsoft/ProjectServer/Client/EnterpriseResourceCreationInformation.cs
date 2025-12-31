using System;
using System.ComponentModel;
using System.Xml;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Contains the properties that can be set when creating an enterprise resource.</summary>
[ScriptType("PS.EnterpriseResourceCreationInformation", ValueObject = true, ServerTypeId = "{4a670666-e25a-42a5-aaf1-f517d9fdae9a}")]
public class EnterpriseResourceCreationInformation : ClientValueObject
{
	private Guid m_id;

	private bool m_isBudget;

	private bool m_isGeneric;

	private bool m_isInactive;

	private string m_name;

	private EnterpriseResourceType m_resourceType;

	/// <summary>Gets or sets the GUID of the enterprise resource.</summary>
	/// <returns>The GUID of the enterprise resource.</returns>
	[Remote]
	public Guid Id
	{
		get
		{
			return m_id;
		}
		set
		{
			m_id = value;
		}
	}

	[Remote]
	public bool IsBudget
	{
		get
		{
			return m_isBudget;
		}
		set
		{
			m_isBudget = value;
		}
	}

	[Remote]
	public bool IsGeneric
	{
		get
		{
			return m_isGeneric;
		}
		set
		{
			m_isGeneric = value;
		}
	}

	[Remote]
	public bool IsInactive
	{
		get
		{
			return m_isInactive;
		}
		set
		{
			m_isInactive = value;
		}
	}

	/// <summary>Gets or sets the name of the enterprise resource.</summary>
	/// <returns>The name of the enterprise resource.</returns>
	[Remote]
	public string Name
	{
		get
		{
			return m_name;
		}
		set
		{
			m_name = value;
		}
	}

	[Remote]
	public EnterpriseResourceType ResourceType
	{
		get
		{
			return m_resourceType;
		}
		set
		{
			m_resourceType = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{4a670666-e25a-42a5-aaf1-f517d9fdae9a}";

	/// <summary>Reserved for internal use.</summary>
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
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsBudget");
		DataConvert.WriteValueToXmlElement(writer, IsBudget, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsGeneric");
		DataConvert.WriteValueToXmlElement(writer, IsGeneric, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsInactive");
		DataConvert.WriteValueToXmlElement(writer, IsInactive, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ResourceType");
		DataConvert.WriteValueToXmlElement(writer, ResourceType, serializationContext);
		writer.WriteEndElement();
		base.WriteToXml(writer, serializationContext);
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="peekedName">The name of the property to initialize.</param>
	/// <param name="reader">The JsonReader object that initializes the property value from the JSON data.</param>
	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "Id":
			flag = true;
			reader.ReadName();
			m_id = reader.ReadGuid();
			break;
		case "IsBudget":
			flag = true;
			reader.ReadName();
			m_isBudget = reader.ReadBoolean();
			break;
		case "IsGeneric":
			flag = true;
			reader.ReadName();
			m_isGeneric = reader.ReadBoolean();
			break;
		case "IsInactive":
			flag = true;
			reader.ReadName();
			m_isInactive = reader.ReadBoolean();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		case "ResourceType":
			flag = true;
			reader.ReadName();
			m_resourceType = reader.ReadEnum<EnterpriseResourceType>();
			break;
		}
		return flag;
	}

	/// <summary>Creates an instance of the EnterpriseResourceCreationInformation class.</summary>
	public EnterpriseResourceCreationInformation()
	{
	}
}
