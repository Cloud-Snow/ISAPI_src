using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.UserCustomActionCollection", ServerTypeId = "{70d1cb2d-d304-4d96-9b54-74b3f400fa28}")]
public sealed class UserCustomActionCollection : ClientObjectCollection<UserCustomAction>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public UserCustomActionCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public UserCustomAction GetById(Guid id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, UserCustomAction> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, UserCustomAction>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, UserCustomAction>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		UserCustomAction value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new UserCustomAction(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}

	[Remote]
	public void Clear()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Clear", null);
		context.AddQuery(query);
	}

	[Remote]
	public UserCustomAction Add()
	{
		ClientRuntimeContext context = base.Context;
		UserCustomAction userCustomAction = new UserCustomAction(context, new ObjectPathMethod(context, base.Path, "Add", null));
		AddChild(userCustomAction);
		return userCustomAction;
	}
}
