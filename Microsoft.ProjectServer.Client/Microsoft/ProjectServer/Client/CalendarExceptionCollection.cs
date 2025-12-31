using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.CalendarExceptionCollection", ServerTypeId = "{1dc8706e-36e9-4812-8740-6d353fcf82b5}")]
public class CalendarExceptionCollection : ClientObjectCollection<CalendarException>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public CalendarExceptionCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public CalendarException GetById(int id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<int, CalendarException> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<int, CalendarException>)value;
		}
		else
		{
			dictionary = new Dictionary<int, CalendarException>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		CalendarException value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new CalendarException(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}

	[Remote]
	public CalendarException Add(CalendarExceptionCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		CalendarException ex = new CalendarException(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		AddChild(ex);
		return ex;
	}

	[Remote]
	public ClientResult<bool> Remove(CalendarException exception)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { exception });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(exception);
		return clientResult;
	}
}
