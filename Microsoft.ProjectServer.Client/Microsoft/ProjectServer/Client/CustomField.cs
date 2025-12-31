using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Contains the properties and methods for an enterprise custom field.</summary>
[ScriptType("PS.CustomField", ServerTypeId = "{02ae9608-fbbc-43bc-8576-dc07dcf4c8d5}")]
public class CustomField : ClientObject
{
	[Remote]
	public Guid AppAlternateId
	{
		get
		{
			CheckUninitializedProperty("AppAlternateId");
			return (Guid)base.ObjectData.Properties["AppAlternateId"];
		}
	}

	/// <summary>Gets or sets the description of the custom field.</summary>
	/// <returns>The custom field description.</returns>
	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
		set
		{
			base.ObjectData.Properties["Description"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Description", value));
			}
		}
	}

	/// <summary>Gets the type of entity (project, task, or resource) for the custom field.</summary>
	/// <returns>The entity type.</returns>
	[Remote]
	public EntityType EntityType
	{
		get
		{
			EntityType entityType;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("EntityType", out var value))
			{
				entityType = (EntityType)value;
			}
			else
			{
				entityType = new EntityType(base.Context, new ObjectPathProperty(base.Context, base.Path, "EntityType"));
				base.ObjectData.ClientObjectProperties["EntityType"] = entityType;
			}
			return entityType;
		}
	}

	/// <summary>Gets the type of the custom field.</summary>
	/// <returns>The custom field type.</returns>
	[Remote]
	public CustomFieldType FieldType
	{
		get
		{
			CheckUninitializedProperty("FieldType");
			return (CustomFieldType)base.ObjectData.Properties["FieldType"];
		}
	}

	/// <summary>Gets or sets the formula that calculates the value of a custom field.</summary>
	/// <returns>The custom field formula.</returns>
	[Remote]
	public string Formula
	{
		get
		{
			CheckUninitializedProperty("Formula");
			return (string)base.ObjectData.Properties["Formula"];
		}
		set
		{
			base.ObjectData.Properties["Formula"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Formula", value));
			}
		}
	}

	/// <summary>Gets the GUID of the custom field.</summary>
	/// <returns>The custom field GUID.</returns>
	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	/// <summary>Gets the internal name of the custom field. Reserved for internal use.</summary>
	/// <returns>The unique custom field internal name.</returns>
	[Remote]
	public string InternalName
	{
		get
		{
			CheckUninitializedProperty("InternalName");
			return (string)base.ObjectData.Properties["InternalName"];
		}
	}

	[Remote]
	public bool IsEditableInVisibility
	{
		get
		{
			CheckUninitializedProperty("IsEditableInVisibility");
			return (bool)base.ObjectData.Properties["IsEditableInVisibility"];
		}
		set
		{
			base.ObjectData.Properties["IsEditableInVisibility"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsEditableInVisibility", value));
			}
		}
	}

	/// <summary>Specifies whether a text custom field can contain multiple lines.</summary>
	/// <returns>True if the text custom field can contain multiple lines; otherwise false.</returns>
	[Remote]
	public bool IsMultilineText
	{
		get
		{
			CheckUninitializedProperty("IsMultilineText");
			return (bool)base.ObjectData.Properties["IsMultilineText"];
		}
		set
		{
			base.ObjectData.Properties["IsMultilineText"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsMultilineText", value));
			}
		}
	}

	/// <summary>Specifies whether a value for the custom field is required when the entity (project, resource, or task) is created.</summary>
	/// <returns>True if a custom field value is required by all entities of the same type; otherwise false.</returns>
	[Remote]
	public bool IsRequired
	{
		get
		{
			CheckUninitializedProperty("IsRequired");
			return (bool)base.ObjectData.Properties["IsRequired"];
		}
		set
		{
			base.ObjectData.Properties["IsRequired"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsRequired", value));
			}
		}
	}

	/// <summary>Specifies whether the custom field value is controlled by a workflow.</summary>
	/// <returns>True if the custom field is controlled by a workflow; otherwise, false.</returns>
	[Remote]
	public bool IsWorkflowControlled
	{
		get
		{
			CheckUninitializedProperty("IsWorkflowControlled");
			return (bool)base.ObjectData.Properties["IsWorkflowControlled"];
		}
		set
		{
			base.ObjectData.Properties["IsWorkflowControlled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsWorkflowControlled", value));
			}
		}
	}

	[Remote]
	public bool LookupAllowMultiSelect
	{
		get
		{
			CheckUninitializedProperty("LookupAllowMultiSelect");
			return (bool)base.ObjectData.Properties["LookupAllowMultiSelect"];
		}
	}

	/// <summary>Gets or sets the GUID of the default value in a lookup table for a custom field.</summary>
	/// <returns>The lookup table default value GUID.</returns>
	[Remote]
	public Guid LookupDefaultValue
	{
		get
		{
			CheckUninitializedProperty("LookupDefaultValue");
			return (Guid)base.ObjectData.Properties["LookupDefaultValue"];
		}
		set
		{
			base.ObjectData.Properties["LookupDefaultValue"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LookupDefaultValue", value));
			}
		}
	}

	[Remote]
	public LookupEntryCollection LookupEntries
	{
		get
		{
			LookupEntryCollection lookupEntryCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("LookupEntries", out var value))
			{
				lookupEntryCollection = (LookupEntryCollection)value;
			}
			else
			{
				lookupEntryCollection = new LookupEntryCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "LookupEntries"));
				base.ObjectData.ClientObjectProperties["LookupEntries"] = lookupEntryCollection;
			}
			return lookupEntryCollection;
		}
	}

	/// <summary>Gets the LookupTable object for a text custom field.</summary>
	/// <returns>The lookup table that the custom field uses.</returns>
	[Remote]
	public LookupTable LookupTable
	{
		get
		{
			LookupTable lookupTable;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("LookupTable", out var value))
			{
				lookupTable = (LookupTable)value;
			}
			else
			{
				lookupTable = new LookupTable(base.Context, new ObjectPathProperty(base.Context, base.Path, "LookupTable"));
				base.ObjectData.ClientObjectProperties["LookupTable"] = lookupTable;
			}
			return lookupTable;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["LookupTable"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LookupTable", value));
			}
		}
	}

	/// <summary>Gets or sets the name of the custom field.</summary>
	/// <returns>The custom field name.</returns>
	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
		set
		{
			base.ObjectData.Properties["Name"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Name", value));
			}
		}
	}

	[Remote]
	public bool RollsDownToAssignments
	{
		get
		{
			CheckUninitializedProperty("RollsDownToAssignments");
			return (bool)base.ObjectData.Properties["RollsDownToAssignments"];
		}
		set
		{
			base.ObjectData.Properties["RollsDownToAssignments"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RollsDownToAssignments", value));
			}
		}
	}

	/// <summary>Gets or sets the way the custom field rolls up to summary tasks.</summary>
	/// <returns>The type of custom field rollup.</returns>
	[Remote]
	public CustomFieldRollupType RollupType
	{
		get
		{
			CheckUninitializedProperty("RollupType");
			return (CustomFieldRollupType)base.ObjectData.Properties["RollupType"];
		}
		set
		{
			base.ObjectData.Properties["RollupType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RollupType", value));
			}
		}
	}

	/// <summary>Creates an instance of the CustomField class.</summary>
	/// <param name="context">Client runtime context for using remote objects.</param>
	/// <param name="objectPath">Path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public CustomField(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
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
		case "AppAlternateId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AppAlternateId"] = reader.ReadGuid();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "EntityType":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("EntityType", EntityType, reader);
			EntityType.FromJson(reader);
			break;
		case "FieldType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FieldType"] = reader.ReadEnum<CustomFieldType>();
			break;
		case "Formula":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Formula"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "InternalName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["InternalName"] = reader.ReadString();
			break;
		case "IsEditableInVisibility":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsEditableInVisibility"] = reader.ReadBoolean();
			break;
		case "IsMultilineText":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsMultilineText"] = reader.ReadBoolean();
			break;
		case "IsRequired":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsRequired"] = reader.ReadBoolean();
			break;
		case "IsWorkflowControlled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsWorkflowControlled"] = reader.ReadBoolean();
			break;
		case "LookupAllowMultiSelect":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LookupAllowMultiSelect"] = reader.ReadBoolean();
			break;
		case "LookupDefaultValue":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LookupDefaultValue"] = reader.ReadGuid();
			break;
		case "LookupEntries":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("LookupEntries", LookupEntries, reader);
			LookupEntries.FromJson(reader);
			break;
		case "LookupTable":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("LookupTable", LookupTable, reader);
			LookupTable.FromJson(reader);
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "RollsDownToAssignments":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RollsDownToAssignments"] = reader.ReadBoolean();
			break;
		case "RollupType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RollupType"] = reader.ReadEnum<CustomFieldRollupType>();
			break;
		}
		return flag;
	}

	/// <summary>Deletes the CustomField object.</summary>
	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}
}
