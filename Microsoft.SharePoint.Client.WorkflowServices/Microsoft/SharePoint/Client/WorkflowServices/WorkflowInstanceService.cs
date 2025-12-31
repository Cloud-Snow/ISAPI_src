using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WorkflowServices;

[ScriptType("SP.WorkflowServices.WorkflowInstanceService", ServerTypeId = "{71252277-2470-4022-bcaf-c4657aa118c3}")]
public class WorkflowInstanceService : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowInstanceService(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public virtual ClientResult<Guid> StartWorkflow(WorkflowSubscription subscription, IDictionary<string, object> payload)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "StartWorkflow", new object[2] { subscription, payload });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<Guid> StartWorkflowOnListItem(WorkflowSubscription subscription, int itemId, IDictionary<string, object> payload)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "StartWorkflowOnListItem", new object[3] { subscription, itemId, payload });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual WorkflowInstance GetInstance(Guid instanceId)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowInstance(context, new ObjectPathMethod(context, base.Path, "GetInstance", new object[1] { instanceId }));
	}

	[Remote]
	public virtual WorkflowInstanceCollection Enumerate(WorkflowSubscription parentSubscription)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowInstanceCollection(context, new ObjectPathMethod(context, base.Path, "Enumerate", new object[1] { parentSubscription }));
	}

	[Remote]
	public virtual WorkflowInstanceCollection EnumerateWithOffset(WorkflowSubscription parentSubscription, int offset)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowInstanceCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateWithOffset", new object[2] { parentSubscription, offset }));
	}

	[Remote]
	public virtual WorkflowInstanceCollection EnumerateInstancesForListItem(Guid listId, int itemId)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowInstanceCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateInstancesForListItem", new object[2] { listId, itemId }));
	}

	[Remote]
	public virtual WorkflowInstanceCollection EnumerateInstancesForListItemWithOffset(Guid listId, int itemId, int offset)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowInstanceCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateInstancesForListItemWithOffset", new object[3] { listId, itemId, offset }));
	}

	[Remote]
	public virtual WorkflowInstanceCollection EnumerateInstancesForSite()
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowInstanceCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateInstancesForSite", null));
	}

	[Remote]
	public virtual WorkflowInstanceCollection EnumerateInstancesForSiteWithOffset(int offset)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowInstanceCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateInstancesForSiteWithOffset", new object[1] { offset }));
	}

	[Remote]
	public virtual ClientResult<int> CountInstances(WorkflowSubscription parentSubscription)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CountInstances", new object[1] { parentSubscription });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<int> CountInstancesWithStatus(WorkflowSubscription parentSubscription, WorkflowStatus status)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CountInstancesWithStatus", new object[2] { parentSubscription, status });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual void CancelWorkflow(WorkflowInstance instance)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CancelWorkflow", new object[1] { instance });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void TerminateWorkflow(WorkflowInstance instance)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "TerminateWorkflow", new object[1] { instance });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void SuspendWorkflow(WorkflowInstance instance)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SuspendWorkflow", new object[1] { instance });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void ResumeWorkflow(WorkflowInstance instance)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ResumeWorkflow", new object[1] { instance });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void PublishCustomEvent(WorkflowInstance instance, string eventName, string payload)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "PublishCustomEvent", new object[3] { instance, eventName, payload });
		context.AddQuery(query);
	}

	[Remote]
	public virtual ClientResult<string> GetDebugInfo(WorkflowInstance instance)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetDebugInfo", new object[1] { instance });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static WorkflowInstanceService GetCurrent(ClientRuntimeContext Context)
	{
		object value = null;
		if (!Context.StaticObjects.TryGetValue("Microsoft$SharePoint$WorkflowServices$WorkflowInstanceService$Current", out value))
		{
			value = new WorkflowInstanceService(Context, new ObjectPathStaticProperty(Context, "{71252277-2470-4022-bcaf-c4657aa118c3}", "Current"));
			Context.StaticObjects["Microsoft$SharePoint$WorkflowServices$WorkflowInstanceService$Current"] = value;
		}
		return (WorkflowInstanceService)value;
	}
}
