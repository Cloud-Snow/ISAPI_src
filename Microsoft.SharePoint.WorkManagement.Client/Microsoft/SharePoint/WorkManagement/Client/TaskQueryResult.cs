using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.TaskQueryResult", ServerTypeId = "{cb846fb7-0b8d-4d39-b1ae-6229c635f25b}")]
public sealed class TaskQueryResult : ClientObject
{
	[Remote]
	public TaskQueryErrorType Error
	{
		get
		{
			CheckUninitializedProperty("Error");
			return (TaskQueryErrorType)base.ObjectData.Properties["Error"];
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
	public TaskClientCollection Results
	{
		get
		{
			TaskClientCollection taskClientCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Results", out var value))
			{
				taskClientCollection = (TaskClientCollection)value;
			}
			else
			{
				taskClientCollection = new TaskClientCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Results"));
				base.ObjectData.ClientObjectProperties["Results"] = taskClientCollection;
			}
			return taskClientCollection;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["Results"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Results", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TaskQueryResult(ClientRuntimeContext context, ObjectPath objectPath)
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
			base.ObjectData.Properties["Error"] = reader.ReadEnum<TaskQueryErrorType>();
			break;
		case "ErrorMessage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ErrorMessage"] = reader.ReadString();
			break;
		case "Results":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Results", Results, reader);
			Results.FromJson(reader);
			break;
		}
		return flag;
	}
}
