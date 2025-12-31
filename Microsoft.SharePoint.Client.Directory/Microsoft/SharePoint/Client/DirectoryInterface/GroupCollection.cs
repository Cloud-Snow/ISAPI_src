using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.GroupCollection", ServerTypeId = "{8e5202ca-8ac3-4cc0-9ebc-9473989e6198}")]
public sealed class GroupCollection : ClientObjectCollection<Group>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public GroupCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void Add(Guid objectId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Add", new object[1] { objectId });
		context.AddQuery(query);
	}

	[Remote]
	public void Remove(Guid objectId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Remove", new object[1] { objectId });
		context.AddQuery(query);
	}
}
