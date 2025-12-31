using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.DraftTask" /> objects.</summary>
[ScriptType("PS.DraftTaskCollection", ServerTypeId = "{e3344236-b586-4346-bbf8-1a123f4f7734}")]
public class DraftTaskCollection : ClientObjectCollection<DraftTask>
{
	/// <summary>Creates an instance of the DraftTaskCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public DraftTaskCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the draft task that is specified by the <see cref="P:Microsoft.ProjectServer.Client.Task.Id" /> value.</summary>
	/// <returns>The draft task.</returns>
	/// <param name="objectId">The string representation of the task GUID.</param>
	[Remote]
	public DraftTask GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, DraftTask> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, DraftTask>)value;
		}
		else
		{
			dictionary = new Dictionary<string, DraftTask>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		DraftTask value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new DraftTask(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public DraftTask GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, DraftTask> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, DraftTask>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, DraftTask>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		DraftTask value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new DraftTask(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Adds the draft task that is specified by the <see cref="T:Microsoft.ProjectServer.Client.TaskCreationInformation" /> object to the collection.</summary>
	/// <returns>The draft task.</returns>
	/// <param name="parameters">The properties of the draft task to create.</param>
	[Remote]
	public DraftTask Add(TaskCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		DraftTask draftTask = new DraftTask(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		draftTask.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(draftTask.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, draftTask);
		context.AddQuery(objectIdentityQuery);
		AddChild(draftTask);
		return draftTask;
	}

	/// <summary>Removes the specified draft task from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="task">The draft task to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(DraftTask task)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { task });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(task);
		return clientResult;
	}
}
