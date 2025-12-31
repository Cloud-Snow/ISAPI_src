using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.LookupTable", ServerTypeId = "{1cd4d39f-f5e6-45ef-af45-434e8d94473a}")]
public class LookupTable : ClientObject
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

	[Remote]
	public LookupEntryCollection Entries
	{
		get
		{
			LookupEntryCollection lookupEntryCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Entries", out var value))
			{
				lookupEntryCollection = (LookupEntryCollection)value;
			}
			else
			{
				lookupEntryCollection = new LookupEntryCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Entries"));
				base.ObjectData.ClientObjectProperties["Entries"] = lookupEntryCollection;
			}
			return lookupEntryCollection;
		}
	}

	[Remote]
	public CustomFieldType FieldType
	{
		get
		{
			CheckUninitializedProperty("FieldType");
			return (CustomFieldType)base.ObjectData.Properties["FieldType"];
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public IEnumerable<LookupMask> Masks
	{
		get
		{
			CheckUninitializedProperty("Masks");
			return (IEnumerable<LookupMask>)base.ObjectData.Properties["Masks"];
		}
	}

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
	public LookupTableSortOrder SortOrder
	{
		get
		{
			CheckUninitializedProperty("SortOrder");
			return (LookupTableSortOrder)base.ObjectData.Properties["SortOrder"];
		}
		set
		{
			base.ObjectData.Properties["SortOrder"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SortOrder", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public LookupTable(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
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
		case "AppAlternateId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AppAlternateId"] = reader.ReadGuid();
			break;
		case "Entries":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Entries", Entries, reader);
			Entries.FromJson(reader);
			break;
		case "FieldType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FieldType"] = reader.ReadEnum<CustomFieldType>();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "Masks":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Masks"] = reader.ReadList<LookupMask>();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "SortOrder":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SortOrder"] = reader.ReadEnum<LookupTableSortOrder>();
			break;
		}
		return flag;
	}

	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}
}
