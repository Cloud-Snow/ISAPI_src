using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.LocationOrientedUserOrderedSession", ServerTypeId = "{3aca594a-48b1-47aa-bbcd-7fd1a2dec5f9}")]
public class LocationOrientedUserOrderedSession : BaseSession
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public LocationOrientedUserOrderedSession(ClientRuntimeContext context, ObjectPath objectPath)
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
	public virtual ClientResult<bool> MovePersonalTaskToLocation(int taskKey, int newLocationKey)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "MovePersonalTaskToLocation", new object[2] { taskKey, newLocationKey });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public LocationGroupClientCollection ReadTasks(TaskQuery query)
	{
		ClientRuntimeContext context = base.Context;
		return new LocationGroupClientCollection(context, new ObjectPathMethod(context, base.Path, "ReadTasks", new object[1] { query }));
	}
}
