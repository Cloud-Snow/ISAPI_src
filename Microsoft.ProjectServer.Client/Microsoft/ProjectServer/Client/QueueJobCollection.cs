using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.QueueJobCollection", ServerTypeId = "{3bd6fad2-f0f8-4f7c-9d38-f83f34c0b2d5}")]
public class QueueJobCollection : ClientObjectCollection<QueueJob>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public QueueJobCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public QueueJob GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, QueueJob> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, QueueJob>)value;
		}
		else
		{
			dictionary = new Dictionary<string, QueueJob>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		QueueJob value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new QueueJob(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public QueueJob GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, QueueJob> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, QueueJob>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, QueueJob>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		QueueJob value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new QueueJob(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}
}
