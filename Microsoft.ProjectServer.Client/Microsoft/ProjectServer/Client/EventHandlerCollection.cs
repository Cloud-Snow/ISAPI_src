using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.EventHandler" /> objects.</summary>
[ScriptType("PS.EventHandlerCollection", ServerTypeId = "{75b6a163-cb27-4513-9bec-47d8e4804a06}")]
public class EventHandlerCollection : ClientObjectCollection<EventHandler>
{
	/// <summary>Creates an instance of the EventHandlerCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public EventHandlerCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the event handler that is specified by the <see cref="P:Microsoft.ProjectServer.Client.EventHandler.Name" /> value.</summary>
	/// <returns>The event handler.</returns>
	/// <param name="objectId">The string representation of the event handler GUID.</param>
	[Remote]
	public EventHandler GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, EventHandler> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, EventHandler>)value;
		}
		else
		{
			dictionary = new Dictionary<string, EventHandler>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		EventHandler value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new EventHandler(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public EventHandler GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, EventHandler> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, EventHandler>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, EventHandler>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		EventHandler value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new EventHandler(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Adds the event handler that is specified by the <see cref="T:Microsoft.ProjectServer.Client.AssignmentCreationInformation" /> object to the collection.</summary>
	/// <returns>The event handler registration information.</returns>
	/// <param name="parameters">The properties of the event handler to create.</param>
	[Remote]
	public EventHandler Add(EventHandlerCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		EventHandler eventHandler = new EventHandler(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		eventHandler.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(eventHandler.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, eventHandler);
		context.AddQuery(objectIdentityQuery);
		AddChild(eventHandler);
		return eventHandler;
	}

	/// <summary>Removes the specified event handler from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="handler">The event handler to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(EventHandler handler)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { handler });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(handler);
		return clientResult;
	}

	/// <summary>Updates the event handler collection.</summary>
	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}
}
