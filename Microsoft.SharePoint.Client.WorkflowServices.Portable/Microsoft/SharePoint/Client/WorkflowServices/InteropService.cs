using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WorkflowServices;

[ScriptType("SP.WorkflowServices.InteropService", ServerTypeId = "{aeda1ae7-a445-429d-ad92-1d6b00df7102}")]
public class InteropService : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public InteropService(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public virtual void EnableEvents(Guid listId, Guid itemGuid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "EnableEvents", new object[2] { listId, itemGuid });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void DisableEvents(Guid listId, Guid itemGuid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DisableEvents", new object[2] { listId, itemGuid });
		context.AddQuery(query);
	}

	[Remote]
	public virtual ClientResult<Guid> StartWorkflow(string associationName, Guid correlationId, Guid listId, Guid itemGuid, IDictionary<string, object> workflowParameters)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "StartWorkflow", new object[5] { associationName, correlationId, listId, itemGuid, workflowParameters });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual void CancelWorkflow(Guid instanceId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CancelWorkflow", new object[1] { instanceId });
		context.AddQuery(query);
	}

	[Remote]
	public static InteropService GetCurrent(ClientRuntimeContext Context)
	{
		object value = null;
		if (!Context.StaticObjects.TryGetValue("Microsoft$SharePoint$WorkflowServices$WorkflowInteropService$Current", out value))
		{
			value = new InteropService(Context, new ObjectPathStaticProperty(Context, "{aeda1ae7-a445-429d-ad92-1d6b00df7102}", "Current"));
			Context.StaticObjects["Microsoft$SharePoint$WorkflowServices$WorkflowInteropService$Current"] = value;
		}
		return (InteropService)value;
	}
}
