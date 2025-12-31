using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.BaseSession", ServerTypeId = "{3fe45b91-5b30-447c-884f-0e1837215ff9}")]
public class BaseSession : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public BaseSession(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public TaskWriteResult CreateTask(string taskName, string description, string localizedStartDate, string localizedDueDate, bool completed, bool pinned, int locationKey, string editUrl)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskWriteResult(context, new ObjectPathMethod(context, base.Path, "CreateTask", new object[8] { taskName, description, localizedStartDate, localizedDueDate, completed, pinned, locationKey, editUrl }));
	}

	[Remote]
	public TaskWriteResult CreatePersonalTaskAndPromoteToProviderTask(string taskName, string description, string localizedStartDate, string localizedDueDate, bool completed, bool pinned, int locationKey)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskWriteResult(context, new ObjectPathMethod(context, base.Path, "CreatePersonalTaskAndPromoteToProviderTask", new object[7] { taskName, description, localizedStartDate, localizedDueDate, completed, pinned, locationKey }));
	}

	[Remote]
	public TaskWriteResult DeleteTask(int taskKey)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskWriteResult(context, new ObjectPathMethod(context, base.Path, "DeleteTask", new object[1] { taskKey }));
	}

	[Remote]
	public TaskWriteResult PinTask(int taskKey)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskWriteResult(context, new ObjectPathMethod(context, base.Path, "PinTask", new object[1] { taskKey }));
	}

	[Remote]
	public TaskWriteResult PromotePersonalTaskToProviderTaskInLocation(int taskKey, int locationId)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskWriteResult(context, new ObjectPathMethod(context, base.Path, "PromotePersonalTaskToProviderTaskInLocation", new object[2] { taskKey, locationId }));
	}

	[Remote]
	public TaskWriteResult RemovePinOnTask(int taskKey)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskWriteResult(context, new ObjectPathMethod(context, base.Path, "RemovePinOnTask", new object[1] { taskKey }));
	}

	[Remote]
	public NonTaskDataReadResult ReadAllNonTaskData()
	{
		ClientRuntimeContext context = base.Context;
		return new NonTaskDataReadResult(context, new ObjectPathMethod(context, base.Path, "ReadAllNonTaskData", null));
	}

	[Remote]
	public CreateRefreshJobResult BeginCacheRefresh()
	{
		ClientRuntimeContext context = base.Context;
		return new CreateRefreshJobResult(context, new ObjectPathMethod(context, base.Path, "BeginCacheRefresh", null));
	}

	[Remote]
	public TaskWriteResult UpdateTaskWithLocalizedValue(int taskKey, WritableTaskField field, string value)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskWriteResult(context, new ObjectPathMethod(context, base.Path, "UpdateTaskWithLocalizedValue", new object[3] { taskKey, field, value }));
	}

	[Remote]
	public CalloutInfo GetCalloutInfo(int taskKey)
	{
		ClientRuntimeContext context = base.Context;
		return new CalloutInfo(context, new ObjectPathMethod(context, base.Path, "GetCalloutInfo", new object[1] { taskKey }));
	}

	[Remote]
	public TaskRefreshResult RefreshSingleTask(int taskKey)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskRefreshResult(context, new ObjectPathMethod(context, base.Path, "RefreshSingleTask", new object[1] { taskKey }));
	}

	[Remote]
	public RefreshResult GetRefreshStatus(int refreshId)
	{
		ClientRuntimeContext context = base.Context;
		return new RefreshResult(context, new ObjectPathMethod(context, base.Path, "GetRefreshStatus", new object[1] { refreshId }));
	}

	[Remote]
	public TaskWriteResult AddAttributeToTask(int taskKey, string attribute)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskWriteResult(context, new ObjectPathMethod(context, base.Path, "AddAttributeToTask", new object[2] { taskKey, attribute }));
	}

	[Remote]
	public TaskWriteResult RemoveAttributeFromTask(int taskKey, string attribute)
	{
		ClientRuntimeContext context = base.Context;
		return new TaskWriteResult(context, new ObjectPathMethod(context, base.Path, "RemoveAttributeFromTask", new object[2] { taskKey, attribute }));
	}

	[Remote]
	public ClientResult<bool> BeginExchangeSync()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "BeginExchangeSync", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<bool> IsExchangeJobPending()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "IsExchangeJobPending", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public RefreshHealthInfo GetRefreshHealthInfo()
	{
		ClientRuntimeContext context = base.Context;
		return new RefreshHealthInfo(context, new ObjectPathMethod(context, base.Path, "GetRefreshHealthInfo", null));
	}

	[Remote]
	public RefreshHistory GetRefreshHistory(DateTime since)
	{
		ClientRuntimeContext context = base.Context;
		return new RefreshHistory(context, new ObjectPathMethod(context, base.Path, "GetRefreshHistory", new object[1] { since }));
	}
}
