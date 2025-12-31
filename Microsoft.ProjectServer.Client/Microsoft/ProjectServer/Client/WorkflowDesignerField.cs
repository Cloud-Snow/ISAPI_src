using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.WorkflowDesignerField", ServerTypeId = "{e7d8c5b4-02b6-42b7-9699-3689cd3f394f}")]
public class WorkflowDesignerField : ClientObject
{
	[Remote]
	public string DisplayName
	{
		get
		{
			CheckUninitializedProperty("DisplayName");
			return (string)base.ObjectData.Properties["DisplayName"];
		}
	}

	[Remote]
	public string Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (string)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public bool IsLookupField
	{
		get
		{
			CheckUninitializedProperty("IsLookupField");
			return (bool)base.ObjectData.Properties["IsLookupField"];
		}
	}

	[Remote]
	public bool IsReadOnly
	{
		get
		{
			CheckUninitializedProperty("IsReadOnly");
			return (bool)base.ObjectData.Properties["IsReadOnly"];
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

	[Remote]
	public FieldType SPFieldType
	{
		get
		{
			CheckUninitializedProperty("SPFieldType");
			return (FieldType)base.ObjectData.Properties["SPFieldType"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowDesignerField(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "DisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayName"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadString();
			break;
		case "IsLookupField":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsLookupField"] = reader.ReadBoolean();
			break;
		case "IsReadOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsReadOnly"] = reader.ReadBoolean();
			break;
		case "LookupEntries":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("LookupEntries", LookupEntries, reader);
			LookupEntries.FromJson(reader);
			break;
		case "SPFieldType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SPFieldType"] = reader.ReadEnum<FieldType>();
			break;
		}
		return flag;
	}
}
