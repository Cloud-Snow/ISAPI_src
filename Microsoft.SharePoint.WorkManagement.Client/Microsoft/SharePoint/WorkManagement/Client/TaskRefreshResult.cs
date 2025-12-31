using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.TaskRefreshResult", ServerTypeId = "{7f3b5192-690d-40f0-a69f-553268333a61}")]
public sealed class TaskRefreshResult : ClientObject
{
	[Remote]
	public string ErrorCorrelationId
	{
		get
		{
			CheckUninitializedProperty("ErrorCorrelationId");
			return (string)base.ObjectData.Properties["ErrorCorrelationId"];
		}
		set
		{
			base.ObjectData.Properties["ErrorCorrelationId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ErrorCorrelationId", value));
			}
		}
	}

	[Remote]
	public RefreshState RefreshState
	{
		get
		{
			CheckUninitializedProperty("RefreshState");
			return (RefreshState)base.ObjectData.Properties["RefreshState"];
		}
		set
		{
			base.ObjectData.Properties["RefreshState"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RefreshState", value));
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
	public TaskRefreshResult(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ErrorCorrelationId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ErrorCorrelationId"] = reader.ReadString();
			break;
		case "RefreshState":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RefreshState"] = reader.ReadEnum<RefreshState>();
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
