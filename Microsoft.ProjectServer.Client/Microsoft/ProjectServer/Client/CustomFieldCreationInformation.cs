using System;
using System.ComponentModel;
using System.Xml;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Contains the properties that can be set when creating an enterprise custom field.</summary>
[ScriptType("PS.CustomFieldCreationInformation", ValueObject = true, ServerTypeId = "{e98c4be3-a6b6-4801-ba6a-9394a5c25177}")]
public class CustomFieldCreationInformation : ClientValueObject
{
	private string m_description;

	private EntityType m_entityType;

	private CustomFieldType m_fieldType;

	private string m_formula;

	private Guid m_id;

	private bool m_isEditableInVisibility;

	private bool m_isMultilineText;

	private bool m_isRequired;

	private bool m_isWorkflowControlled;

	private bool m_lookupAllowMultiSelect;

	private Guid m_lookupDefaultValue;

	private LookupTable m_lookupTable;

	private string m_name;

	/// <summary>Gets or sets the description of the custom field.</summary>
	/// <returns>The custom field description.</returns>
	[Remote]
	public string Description
	{
		get
		{
			return m_description;
		}
		set
		{
			m_description = value;
		}
	}

	/// <summary>Gets or sets the type of entity (project, task, or resource) for the custom field.</summary>
	/// <returns>The entity type.</returns>
	[Remote]
	public EntityType EntityType
	{
		get
		{
			return m_entityType;
		}
		set
		{
			m_entityType = value;
		}
	}

	/// <summary>Gets or sets the type of the custom field.</summary>
	/// <returns>The custom field type.</returns>
	[Remote]
	public CustomFieldType FieldType
	{
		get
		{
			return m_fieldType;
		}
		set
		{
			m_fieldType = value;
		}
	}

	/// <summary>Gets or sets the formula that calculates the value of a custom field.</summary>
	/// <returns>The custom field formula.</returns>
	[Remote]
	public string Formula
	{
		get
		{
			return m_formula;
		}
		set
		{
			m_formula = value;
		}
	}

	/// <summary>Gets or sets the GUID of the custom field.</summary>
	/// <returns>The custom field GUID.</returns>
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
	public bool IsEditableInVisibility
	{
		get
		{
			return m_isEditableInVisibility;
		}
		set
		{
			m_isEditableInVisibility = value;
		}
	}

	/// <summary>Specifies whether a text custom field can contain multiple lines.</summary>
	/// <returns>True if the text custom field can contain multiple lines; otherwise false.</returns>
	[Remote]
	public bool IsMultilineText
	{
		get
		{
			return m_isMultilineText;
		}
		set
		{
			m_isMultilineText = value;
		}
	}

	/// <summary>Specifies whether a value for the custom field is required when the entity (project, resource, or task) is created.</summary>
	/// <returns>True if a custom field value is required by all entities of the same type; otherwise false.</returns>
	[Remote]
	public bool IsRequired
	{
		get
		{
			return m_isRequired;
		}
		set
		{
			m_isRequired = value;
		}
	}

	/// <summary>Specifies whether the custom field value is controlled by a workflow.</summary>
	/// <returns>True if the custom field is controlled by a workflow; otherwise, false.</returns>
	[Remote]
	public bool IsWorkflowControlled
	{
		get
		{
			return m_isWorkflowControlled;
		}
		set
		{
			m_isWorkflowControlled = value;
		}
	}

	[Remote]
	public bool LookupAllowMultiSelect
	{
		get
		{
			return m_lookupAllowMultiSelect;
		}
		set
		{
			m_lookupAllowMultiSelect = value;
		}
	}

	/// <summary>Gets or sets the GUID of the default value in a lookup table for a custom field.</summary>
	/// <returns>The lookup table default value GUID.</returns>
	[Remote]
	public Guid LookupDefaultValue
	{
		get
		{
			return m_lookupDefaultValue;
		}
		set
		{
			m_lookupDefaultValue = value;
		}
	}

	/// <summary>Gets or sets the LookupTable object for a text custom field.</summary>
	/// <returns>The lookup table that the custom field uses.</returns>
	[Remote]
	public LookupTable LookupTable
	{
		get
		{
			return m_lookupTable;
		}
		set
		{
			m_lookupTable = value;
		}
	}

	/// <summary>Gets or sets the name of the custom field.</summary>
	/// <returns>The custom field name.</returns>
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

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{e98c4be3-a6b6-4801-ba6a-9394a5c25177}";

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
		writer.WriteAttributeString("Name", "Description");
		DataConvert.WriteValueToXmlElement(writer, Description, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "EntityType");
		DataConvert.WriteValueToXmlElement(writer, EntityType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "FieldType");
		DataConvert.WriteValueToXmlElement(writer, FieldType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Formula");
		DataConvert.WriteValueToXmlElement(writer, Formula, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsEditableInVisibility");
		DataConvert.WriteValueToXmlElement(writer, IsEditableInVisibility, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsMultilineText");
		DataConvert.WriteValueToXmlElement(writer, IsMultilineText, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsRequired");
		DataConvert.WriteValueToXmlElement(writer, IsRequired, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsWorkflowControlled");
		DataConvert.WriteValueToXmlElement(writer, IsWorkflowControlled, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LookupAllowMultiSelect");
		DataConvert.WriteValueToXmlElement(writer, LookupAllowMultiSelect, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LookupDefaultValue");
		DataConvert.WriteValueToXmlElement(writer, LookupDefaultValue, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "LookupTable");
		DataConvert.WriteValueToXmlElement(writer, LookupTable, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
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
		case "Description":
			flag = true;
			reader.ReadName();
			m_description = reader.ReadString();
			break;
		case "FieldType":
			flag = true;
			reader.ReadName();
			m_fieldType = reader.ReadEnum<CustomFieldType>();
			break;
		case "Formula":
			flag = true;
			reader.ReadName();
			m_formula = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			m_id = reader.ReadGuid();
			break;
		case "IsEditableInVisibility":
			flag = true;
			reader.ReadName();
			m_isEditableInVisibility = reader.ReadBoolean();
			break;
		case "IsMultilineText":
			flag = true;
			reader.ReadName();
			m_isMultilineText = reader.ReadBoolean();
			break;
		case "IsRequired":
			flag = true;
			reader.ReadName();
			m_isRequired = reader.ReadBoolean();
			break;
		case "IsWorkflowControlled":
			flag = true;
			reader.ReadName();
			m_isWorkflowControlled = reader.ReadBoolean();
			break;
		case "LookupAllowMultiSelect":
			flag = true;
			reader.ReadName();
			m_lookupAllowMultiSelect = reader.ReadBoolean();
			break;
		case "LookupDefaultValue":
			flag = true;
			reader.ReadName();
			m_lookupDefaultValue = reader.ReadGuid();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		}
		return flag;
	}

	/// <summary>Creates an instance of the CustomFieldCreationInformation class.</summary>
	public CustomFieldCreationInformation()
	{
	}
}
