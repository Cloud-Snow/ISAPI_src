using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.CalendarCollection", ServerTypeId = "{6b87f4a3-a6de-4d12-9ddf-12a93b9677ce}")]
public class CalendarCollection : ClientObjectCollection<Calendar>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public CalendarCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public Calendar Add(CalendarCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		Calendar calendar = new Calendar(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		calendar.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(calendar.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, calendar);
		context.AddQuery(objectIdentityQuery);
		AddChild(calendar);
		return calendar;
	}

	[Remote]
	public ClientResult<bool> Remove(Calendar calendar)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { calendar });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(calendar);
		return clientResult;
	}

	[Remote]
	public Calendar GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, Calendar> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, Calendar>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Calendar>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		Calendar value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new Calendar(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public Calendar GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, Calendar> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, Calendar>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, Calendar>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		Calendar value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new Calendar(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}
}
