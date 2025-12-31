using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.Event" /> objects.</summary>
[ScriptType("PS.EventCollection", ServerTypeId = "{a6c97dfd-0fc0-49d7-94be-aed4f31f27ce}")]
public class EventCollection : ClientObjectCollection<Event>
{
	/// <summary>Creates an instance of the EventCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public EventCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the event that is specified by the <see cref="P:Microsoft.ProjectServer.Client.Event.Id" /> value.</summary>
	/// <returns>The event.</returns>
	/// <param name="objectId">The string representation of the event GUID.</param>
	[Remote]
	public Event GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, Event> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, Event>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Event>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		Event value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new Event(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public Event GetByInt(int id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<int, Event> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByInt", out var value))
		{
			dictionary = (Dictionary<int, Event>)value;
		}
		else
		{
			dictionary = new Dictionary<int, Event>();
			base.ObjectData.MethodReturnObjects["GetByInt"] = dictionary;
		}
		Event value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new Event(context, new ObjectPathMethod(context, base.Path, "GetByInt", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}
}
