using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.TimeSheetWorkCollection", ServerTypeId = "{c6f3588a-58a7-4b05-8a52-785f57a11188}")]
public class TimeSheetWorkCollection : ClientObjectCollection<TimeSheetWork>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public TimeSheetWorkCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public TimeSheetWork GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, TimeSheetWork> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, TimeSheetWork>)value;
		}
		else
		{
			dictionary = new Dictionary<string, TimeSheetWork>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		TimeSheetWork value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new TimeSheetWork(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public TimeSheetWork GetByStartDate(DateTime start)
	{
		ClientRuntimeContext context = base.Context;
		return new TimeSheetWork(context, new ObjectPathMethod(context, base.Path, "GetByStartDate", new object[1] { start }));
	}

	[Remote]
	public TimeSheetWork Add(TimeSheetWorkCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		TimeSheetWork timeSheetWork = new TimeSheetWork(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		timeSheetWork.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(timeSheetWork.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, timeSheetWork);
		context.AddQuery(objectIdentityQuery);
		AddChild(timeSheetWork);
		return timeSheetWork;
	}

	[Remote]
	public ClientResult<bool> Remove(TimeSheetWork work)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { work });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(work);
		return clientResult;
	}
}
