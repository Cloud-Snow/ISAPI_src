using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.EventReceiverDefinitionCollection", ServerTypeId = "{8aef5b03-f05e-46e9-9537-6c3aad574b7a}")]
public class EventReceiverDefinitionCollection : ClientObjectCollection<EventReceiverDefinition>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public EventReceiverDefinitionCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public EventReceiverDefinition GetById(Guid eventReceiverId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, EventReceiverDefinition> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, EventReceiverDefinition>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, EventReceiverDefinition>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		EventReceiverDefinition value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(eventReceiverId, out value2))
		{
			return value2;
		}
		value2 = new EventReceiverDefinition(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { eventReceiverId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[eventReceiverId] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public EventReceiverDefinition Add(EventReceiverDefinitionCreationInformation eventReceiverCreationInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new EventReceiverDefinition(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { eventReceiverCreationInformation }));
	}
}
