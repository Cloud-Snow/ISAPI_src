using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.DraftTaskLink", ServerTypeId = "{cd90b992-1932-4c4c-a4d8-299b9f9ed079}")]
public class DraftTaskLink : TaskLink
{
	[Remote]
	public DependencyType DependencyType
	{
		get
		{
			CheckUninitializedProperty("DependencyType");
			return (DependencyType)base.ObjectData.Properties["DependencyType"];
		}
		set
		{
			base.ObjectData.Properties["DependencyType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DependencyType", value));
			}
		}
	}

	[Remote]
	public DraftTask End
	{
		get
		{
			DraftTask draftTask;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("End", out var value))
			{
				draftTask = (DraftTask)value;
			}
			else
			{
				draftTask = new DraftTask(base.Context, new ObjectPathProperty(base.Context, base.Path, "End"));
				base.ObjectData.ClientObjectProperties["End"] = draftTask;
			}
			return draftTask;
		}
	}

	[Remote]
	public DraftTask Start
	{
		get
		{
			DraftTask draftTask;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Start", out var value))
			{
				draftTask = (DraftTask)value;
			}
			else
			{
				draftTask = new DraftTask(base.Context, new ObjectPathProperty(base.Context, base.Path, "Start"));
				base.ObjectData.ClientObjectProperties["Start"] = draftTask;
			}
			return draftTask;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public DraftTaskLink(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "DependencyType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DependencyType"] = reader.ReadEnum<DependencyType>();
			break;
		case "End":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("End", End, reader);
			End.FromJson(reader);
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Start", Start, reader);
			Start.FromJson(reader);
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
