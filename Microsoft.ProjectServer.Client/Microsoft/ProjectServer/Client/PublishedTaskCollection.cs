using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of tasks in a published project.</summary>
[ScriptType("PS.PublishedTaskCollection", ServerTypeId = "{d9b3228f-072b-4c87-99b6-72778aabedc4}")]
public class PublishedTaskCollection : ClientObjectCollection<PublishedTask>
{
	/// <summary>Creates an instance of the PublishedTaskCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public PublishedTaskCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the task that is specified by the <see cref="P:Microsoft.ProjectServer.Client.Task.Id" /> value.</summary>
	/// <returns>The task in the published project.</returns>
	/// <param name="objectId">The string representation of the task GUID.</param>
	[Remote]
	public PublishedTask GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, PublishedTask> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, PublishedTask>)value;
		}
		else
		{
			dictionary = new Dictionary<string, PublishedTask>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		PublishedTask value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new PublishedTask(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public PublishedTask GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, PublishedTask> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, PublishedTask>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, PublishedTask>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		PublishedTask value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new PublishedTask(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}
}
