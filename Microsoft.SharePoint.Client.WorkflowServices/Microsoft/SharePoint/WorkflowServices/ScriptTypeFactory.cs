using System;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.WorkflowServices;

namespace Microsoft.SharePoint.WorkflowServices;

public class ScriptTypeFactory : IScriptTypeFactory
{
	public IFromJson CreateObjectFromScriptType(string scriptType, ClientRuntimeContext context)
	{
		if (scriptType == null)
		{
			throw new ArgumentNullException("scriptType");
		}
		return scriptType switch
		{
			"SP.WorkflowServices.WorkflowDefinition" => new WorkflowDefinition(context, null), 
			"SP.WorkflowServices.WorkflowDefinitionCollection" => new WorkflowDefinitionCollection(context, null), 
			"SP.WorkflowServices.WorkflowDeploymentService" => new WorkflowDeploymentService(context, null), 
			"SP.WorkflowServices.WorkflowInstance" => new WorkflowInstance(context, null), 
			"SP.WorkflowServices.WorkflowInstanceCollection" => new WorkflowInstanceCollection(context, null), 
			"SP.WorkflowServices.WorkflowInstanceService" => new WorkflowInstanceService(context, null), 
			"SP.WorkflowServices.InteropService" => new InteropService(context, null), 
			"SP.WorkflowServices.WorkflowServicesManager" => new WorkflowServicesManager(context, (ObjectPath)null), 
			"SP.WorkflowServices.WorkflowSubscription" => new WorkflowSubscription(context, null), 
			"SP.WorkflowServices.WorkflowSubscriptionCollection" => new WorkflowSubscriptionCollection(context, null), 
			"SP.WorkflowServices.WorkflowSubscriptionService" => new WorkflowSubscriptionService(context, null), 
			_ => null, 
		};
	}
}
