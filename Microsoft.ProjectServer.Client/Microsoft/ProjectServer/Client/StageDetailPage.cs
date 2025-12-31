using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.StageDetailPage", ServerTypeId = "{d7235d2f-6f0b-4e9d-a7e3-292e59507386}")]
public class StageDetailPage : ClientObject
{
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
	public ProjectDetailPage Page
	{
		get
		{
			ProjectDetailPage projectDetailPage;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Page", out var value))
			{
				projectDetailPage = (ProjectDetailPage)value;
			}
			else
			{
				projectDetailPage = new ProjectDetailPage(base.Context, new ObjectPathProperty(base.Context, base.Path, "Page"));
				base.ObjectData.ClientObjectProperties["Page"] = projectDetailPage;
			}
			return projectDetailPage;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["Page"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Page", value));
			}
		}
	}

	[Remote]
	public int Position
	{
		get
		{
			CheckUninitializedProperty("Position");
			return (int)base.ObjectData.Properties["Position"];
		}
		set
		{
			base.ObjectData.Properties["Position"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Position", value));
			}
		}
	}

	[Remote]
	public bool RequiresAttention
	{
		get
		{
			CheckUninitializedProperty("RequiresAttention");
			return (bool)base.ObjectData.Properties["RequiresAttention"];
		}
		set
		{
			base.ObjectData.Properties["RequiresAttention"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RequiresAttention", value));
			}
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
	public StageDetailPage(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "Page":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Page", Page, reader);
			Page.FromJson(reader);
			break;
		case "Position":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Position"] = reader.ReadInt32();
			break;
		case "RequiresAttention":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RequiresAttention"] = reader.ReadBoolean();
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
