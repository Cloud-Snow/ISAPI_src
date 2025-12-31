using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WorkflowServices;

[ScriptType("SP.WorkflowServices.WorkflowServicesManager", ServerTypeId = "{4ccc7f0e-bf7e-4477-999c-6458a73d0039}")]
public sealed class WorkflowServicesManager : ClientObject
{
	[Remote]
	public string AppId
	{
		get
		{
			CheckUninitializedProperty("AppId");
			return (string)base.ObjectData.Properties["AppId"];
		}
	}

	[Remote]
	public bool IsConnected
	{
		get
		{
			CheckUninitializedProperty("IsConnected");
			return (bool)base.ObjectData.Properties["IsConnected"];
		}
	}

	[Remote]
	public string ScopePath
	{
		get
		{
			CheckUninitializedProperty("ScopePath");
			return (string)base.ObjectData.Properties["ScopePath"];
		}
	}

	[Remote]
	public WorkflowServiceHealthStatus ServiceHealthStatus
	{
		get
		{
			CheckUninitializedProperty("ServiceHealthStatus");
			return (WorkflowServiceHealthStatus)base.ObjectData.Properties["ServiceHealthStatus"];
		}
	}

	public WorkflowServicesManager(ClientRuntimeContext context, Web web)
		: this(context, new ObjectPathConstructor(context, "{4ccc7f0e-bf7e-4477-999c-6458a73d0039}", new object[1] { web }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowServicesManager(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "AppId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AppId"] = reader.ReadString();
			break;
		case "IsConnected":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsConnected"] = reader.ReadBoolean();
			break;
		case "ScopePath":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScopePath"] = reader.ReadString();
			break;
		case "ServiceHealthStatus":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServiceHealthStatus"] = reader.ReadEnum<WorkflowServiceHealthStatus>();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<bool> IsIntegratedApp()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "IsIntegratedApp", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public WorkflowDeploymentService GetWorkflowDeploymentService()
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowDeploymentService(context, new ObjectPathMethod(context, base.Path, "GetWorkflowDeploymentService", null));
	}

	[Remote]
	public WorkflowInstanceService GetWorkflowInstanceService()
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowInstanceService(context, new ObjectPathMethod(context, base.Path, "GetWorkflowInstanceService", null));
	}

	[Remote]
	public InteropService GetWorkflowInteropService()
	{
		ClientRuntimeContext context = base.Context;
		return new InteropService(context, new ObjectPathMethod(context, base.Path, "GetWorkflowInteropService", null));
	}

	[Remote]
	public WorkflowSubscriptionService GetWorkflowSubscriptionService()
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowSubscriptionService(context, new ObjectPathMethod(context, base.Path, "GetWorkflowSubscriptionService", null));
	}
}
