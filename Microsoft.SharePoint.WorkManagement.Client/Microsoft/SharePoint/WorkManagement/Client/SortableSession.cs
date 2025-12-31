using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.SortableSession", ServerTypeId = "{5c81f0ea-999b-411e-a692-5962b32b206f}")]
public class SortableSession : BaseSession
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public SortableSession(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public TaskClientCollection ReadTasks(SortableTaskQuery query)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskClientCollection(context, new ObjectPathMethod(context, base.Path, "ReadTasks", new object[1] { query }));
	}
}
