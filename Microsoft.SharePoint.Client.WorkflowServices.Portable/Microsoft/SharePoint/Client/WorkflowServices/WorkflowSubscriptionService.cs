using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WorkflowServices;

[ScriptType("SP.WorkflowServices.WorkflowSubscriptionService", ServerTypeId = "{fc956693-2419-4950-8963-52ebc3e46501}")]
public class WorkflowSubscriptionService : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowSubscriptionService(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public virtual ClientResult<Guid> PublishSubscription(WorkflowSubscription subscription)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "PublishSubscription", new object[1] { subscription });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<Guid> PublishSubscriptionForList(WorkflowSubscription subscription, Guid listId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "PublishSubscriptionForList", new object[2] { subscription, listId });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual void RegisterInterestInList(Guid listId, string eventName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "RegisterInterestInList", new object[2] { listId, eventName });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void RegisterInterestInHostWebList(Guid listId, string eventName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "RegisterInterestInHostWebList", new object[2] { listId, eventName });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void UnregisterInterestInList(Guid listId, string eventName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UnregisterInterestInList", new object[2] { listId, eventName });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void UnregisterInterestInHostWebList(Guid listId, string eventName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UnregisterInterestInHostWebList", new object[2] { listId, eventName });
		context.AddQuery(query);
	}

	[Remote]
	public virtual WorkflowSubscription GetSubscription(Guid subscriptionId)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowSubscription(context, new ObjectPathMethod(context, base.Path, "GetSubscription", new object[1] { subscriptionId }));
	}

	[Remote]
	public virtual void DeleteSubscription(Guid subscriptionId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteSubscription", new object[1] { subscriptionId });
		context.AddQuery(query);
	}

	[Remote]
	public virtual WorkflowSubscriptionCollection EnumerateSubscriptions()
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowSubscriptionCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateSubscriptions", null));
	}

	[Remote]
	public virtual WorkflowSubscriptionCollection EnumerateSubscriptionsByDefinition(Guid definitionId)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowSubscriptionCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateSubscriptionsByDefinition", new object[1] { definitionId }));
	}

	[Remote]
	public virtual WorkflowSubscriptionCollection EnumerateSubscriptionsByEventSource(Guid eventSourceId)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowSubscriptionCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateSubscriptionsByEventSource", new object[1] { eventSourceId }));
	}

	[Remote]
	public virtual WorkflowSubscriptionCollection EnumerateSubscriptionsByList(Guid listId)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowSubscriptionCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateSubscriptionsByList", new object[1] { listId }));
	}

	[Remote]
	public virtual WorkflowSubscriptionCollection EnumerateSubscriptionsByListWithContentType(Guid listId, bool includeContentTypeSpecified)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowSubscriptionCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateSubscriptionsByListWithContentType", new object[2] { listId, includeContentTypeSpecified }));
	}

	[Remote]
	public virtual WorkflowSubscriptionCollection EnumerateSubscriptionsByListAndParentContentType(Guid listId, ContentTypeId parentContentTypeId, bool includeNoContentTypeSpecified)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && parentContentTypeId != null && parentContentTypeId.StringValue == null)
		{
			throw ClientUtility.CreateArgumentNullException("parentContentTypeId.StringValue");
		}
		return new WorkflowSubscriptionCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateSubscriptionsByListAndParentContentType", new object[3] { listId, parentContentTypeId, includeNoContentTypeSpecified }));
	}

	[Remote]
	public static WorkflowSubscriptionService GetCurrent(ClientRuntimeContext Context)
	{
		object value = null;
		if (!Context.StaticObjects.TryGetValue("Microsoft$SharePoint$WorkflowServices$WorkflowSubscriptionService$Current", out value))
		{
			value = new WorkflowSubscriptionService(Context, new ObjectPathStaticProperty(Context, "{fc956693-2419-4950-8963-52ebc3e46501}", "Current"));
			Context.StaticObjects["Microsoft$SharePoint$WorkflowServices$WorkflowSubscriptionService$Current"] = value;
		}
		return (WorkflowSubscriptionService)value;
	}
}
