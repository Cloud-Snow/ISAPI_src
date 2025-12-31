using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.LocationOrientedSortableSession", ServerTypeId = "{a4da2e47-975b-4352-934a-4dfe0167d509}")]
public class LocationOrientedSortableSession : BaseSession
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public LocationOrientedSortableSession(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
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
	public LocationGroupClientCollection ReadTasks(SortableTaskQuery query)
	{
		ClientRuntimeContext context = base.Context;
		return new LocationGroupClientCollection(context, new ObjectPathMethod(context, base.Path, "ReadTasks", new object[1] { query }));
	}
}
