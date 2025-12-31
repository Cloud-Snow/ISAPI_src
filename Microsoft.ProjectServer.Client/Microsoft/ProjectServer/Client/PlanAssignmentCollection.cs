using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.PlanAssignmentCollection", ServerTypeId = "{4dce929e-5819-498a-893c-113ab27882c9}")]
public class PlanAssignmentCollection : ClientObjectCollection<PlanAssignment>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public PlanAssignmentCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public PlanAssignment GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, PlanAssignment> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, PlanAssignment>)value;
		}
		else
		{
			dictionary = new Dictionary<string, PlanAssignment>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		PlanAssignment value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new PlanAssignment(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public PlanAssignment GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, PlanAssignment> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, PlanAssignment>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, PlanAssignment>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		PlanAssignment value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new PlanAssignment(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	[Remote]
	public PlanAssignment Add(PlanAssignmentCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		PlanAssignment planAssignment = new PlanAssignment(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		planAssignment.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(planAssignment.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, planAssignment);
		context.AddQuery(objectIdentityQuery);
		AddChild(planAssignment);
		return planAssignment;
	}

	[Remote]
	public ClientResult<bool> Remove(PlanAssignment assignment)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { assignment });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(assignment);
		return clientResult;
	}
}
