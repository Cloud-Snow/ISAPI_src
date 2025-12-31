using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;

namespace Microsoft.SharePoint.Client.WorkflowServices;

[ScriptType("SP.WorkflowServices.WorkflowDeploymentService", ServerTypeId = "{3573a52f-3a27-4700-a08e-822c191c2c5d}")]
public class WorkflowDeploymentService : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowDeploymentService(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ClientResult<string> GetDesignerActions(Web web)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetDesignerActions", new object[1] { web });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<IDictionary<string, string>> GetActivitySignatures(DateTime lastChanged)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetActivitySignatures", new object[1] { lastChanged });
		context.AddQuery(clientAction);
		ClientResult<IDictionary<string, string>> clientResult = new ClientResult<IDictionary<string, string>>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<Guid> SaveDefinition(WorkflowDefinition definition)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "SaveDefinition", new object[1] { definition });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<string> ValidateActivity(string activityXaml)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ValidateActivity", new object[1] { activityXaml });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual void PublishDefinition(Guid definitionId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "PublishDefinition", new object[1] { definitionId });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void DeprecateDefinition(Guid definitionId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeprecateDefinition", new object[1] { definitionId });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void DeleteDefinition(Guid definitionId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteDefinition", new object[1] { definitionId });
		context.AddQuery(query);
	}

	[Remote]
	public virtual WorkflowDefinitionCollection EnumerateDefinitions(bool publishedOnly)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowDefinitionCollection(context, new ObjectPathMethod(context, base.Path, "EnumerateDefinitions", new object[1] { publishedOnly }));
	}

	[Remote]
	public virtual WorkflowDefinition GetDefinition(Guid definitionId)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowDefinition(context, new ObjectPathMethod(context, base.Path, "GetDefinition", new object[1] { definitionId }));
	}

	[Remote]
	public virtual void SaveCollateral(Guid workflowDefinitionId, string leafFileName, Stream fileContent)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SaveCollateral", new object[3] { workflowDefinitionId, leafFileName, fileContent });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void DeleteCollateral(Guid workflowDefinitionId, string leafFileName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteCollateral", new object[2] { workflowDefinitionId, leafFileName });
		context.AddQuery(query);
	}

	[Remote]
	public virtual ClientResult<string> GetCollateralUri(Guid workflowDefinitionId, string leafFileName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetCollateralUri", new object[2] { workflowDefinitionId, leafFileName });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<string> PackageDefinition(Guid definitionId, string packageDefaultFilename, string packageTitle, string packageDescription)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "PackageDefinition", new object[4] { definitionId, packageDefaultFilename, packageTitle, packageDescription });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientObjectList<AppInstance> EnumerateIntegratedApps()
	{
		ClientRuntimeContext context = base.Context;
		return new ClientObjectList<AppInstance>(context, new ObjectPathMethod(context, base.Path, "EnumerateIntegratedApps", null));
	}

	[Remote]
	public virtual ClientResult<bool> IsIntegratedApp()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "IsIntegratedApp", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
