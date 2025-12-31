using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.StageCustomField", ServerTypeId = "{c2b6a35d-b90b-4396-bb02-db8e34966013}")]
public class StageCustomField : ClientObject
{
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
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
	}

	[Remote]
	public bool ReadOnly
	{
		get
		{
			CheckUninitializedProperty("ReadOnly");
			return (bool)base.ObjectData.Properties["ReadOnly"];
		}
	}

	[Remote]
	public bool Required
	{
		get
		{
			CheckUninitializedProperty("Required");
			return (bool)base.ObjectData.Properties["Required"];
		}
	}

	[Remote]
	public Stage Stage
	{
		get
		{
			Stage stage;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Stage", out var value))
			{
				stage = (Stage)value;
			}
			else
			{
				stage = new Stage(base.Context, new ObjectPathProperty(base.Context, base.Path, "Stage"));
				base.ObjectData.ClientObjectProperties["Stage"] = stage;
			}
			return stage;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public StageCustomField(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "ReadOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ReadOnly"] = reader.ReadBoolean();
			break;
		case "Required":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Required"] = reader.ReadBoolean();
			break;
		case "Stage":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Stage", Stage, reader);
			Stage.FromJson(reader);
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
