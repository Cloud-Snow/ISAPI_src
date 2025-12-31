using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.UserOrderedSession", ServerTypeId = "{76163d46-cd0d-4782-9069-9143cc45b991}")]
public class UserOrderedSession : BaseSession
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public UserOrderedSession(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public virtual void ReorderTask(int taskKey, int newAfterTaskKey)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ReorderTask", new object[2] { taskKey, newAfterTaskKey });
		context.AddQuery(query);
	}

	[Remote]
	public TaskClientCollection ReadTasks(TaskQuery query)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskClientCollection(context, new ObjectPathMethod(context, base.Path, "ReadTasks", new object[1] { query }));
	}
}
