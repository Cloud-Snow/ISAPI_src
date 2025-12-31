using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.TimeSheetPeriodCollection", ServerTypeId = "{c9cbfceb-a676-404d-b2d0-36adc487e9bc}")]
public class TimeSheetPeriodCollection : ClientObjectCollection<TimeSheetPeriod>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public TimeSheetPeriodCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public TimeSheetPeriod GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, TimeSheetPeriod> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, TimeSheetPeriod>)value;
		}
		else
		{
			dictionary = new Dictionary<string, TimeSheetPeriod>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		TimeSheetPeriod value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new TimeSheetPeriod(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public TimeSheetPeriod GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, TimeSheetPeriod> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, TimeSheetPeriod>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, TimeSheetPeriod>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		TimeSheetPeriod value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new TimeSheetPeriod(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}
}
