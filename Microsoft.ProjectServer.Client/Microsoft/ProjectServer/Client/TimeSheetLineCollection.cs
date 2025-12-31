using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.TimeSheetLineCollection", ServerTypeId = "{ddc5194e-5c76-4720-80a9-ee3373a82de6}")]
public class TimeSheetLineCollection : ClientObjectCollection<TimeSheetLine>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public TimeSheetLineCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public TimeSheetLine GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, TimeSheetLine> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, TimeSheetLine>)value;
		}
		else
		{
			dictionary = new Dictionary<string, TimeSheetLine>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		TimeSheetLine value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new TimeSheetLine(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public TimeSheetLine GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, TimeSheetLine> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, TimeSheetLine>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, TimeSheetLine>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		TimeSheetLine value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new TimeSheetLine(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	[Remote]
	public TimeSheetLine Add(TimeSheetLineCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		TimeSheetLine timeSheetLine = new TimeSheetLine(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		timeSheetLine.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(timeSheetLine.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, timeSheetLine);
		context.AddQuery(objectIdentityQuery);
		AddChild(timeSheetLine);
		return timeSheetLine;
	}

	[Remote]
	public ClientResult<bool> Remove(TimeSheetLine line)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { line });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(line);
		return clientResult;
	}
}
