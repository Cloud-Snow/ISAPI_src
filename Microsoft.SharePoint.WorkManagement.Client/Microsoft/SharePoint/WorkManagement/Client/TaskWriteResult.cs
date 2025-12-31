using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.TaskWriteResult", ServerTypeId = "{b43c5cfa-0632-4f49-b196-0af62106cc46}")]
public sealed class TaskWriteResult : ClientObject
{
	[Remote]
	public WriteFieldErrorType Error
	{
		get
		{
			CheckUninitializedProperty("Error");
			return (WriteFieldErrorType)base.ObjectData.Properties["Error"];
		}
		set
		{
			base.ObjectData.Properties["Error"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Error", value));
			}
		}
	}

	[Remote]
	public string ErrorMessage
	{
		get
		{
			CheckUninitializedProperty("ErrorMessage");
			return (string)base.ObjectData.Properties["ErrorMessage"];
		}
		set
		{
			base.ObjectData.Properties["ErrorMessage"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ErrorMessage", value));
			}
		}
	}

	[Remote]
	public Task Result
	{
		get
		{
			Task task;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Result", out var value))
			{
				task = (Task)value;
			}
			else
			{
				task = new Task(base.Context, new ObjectPathProperty(base.Context, base.Path, "Result"));
				base.ObjectData.ClientObjectProperties["Result"] = task;
			}
			return task;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["Result"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Result", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TaskWriteResult(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Error":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Error"] = reader.ReadEnum<WriteFieldErrorType>();
			break;
		case "ErrorMessage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ErrorMessage"] = reader.ReadString();
			break;
		case "Result":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Result", Result, reader);
			Result.FromJson(reader);
			break;
		}
		return flag;
	}
}
