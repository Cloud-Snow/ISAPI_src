using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.UserCollection", ServerTypeId = "{3a8b1411-9e38-4c71-be2e-6151d598b351}")]
public sealed class UserCollection : ClientObjectCollection<User>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public UserCollection(ClientRuntimeContext context, ObjectPath objectPath)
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
