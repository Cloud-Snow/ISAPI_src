using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Workflow;

[ScriptType("SP.Workflow.WorkflowAssociationCollection", ServerTypeId = "{4e1196ea-ce71-4aa9-b3c0-3f8da05deec9}")]
public class WorkflowAssociationCollection : ClientObjectCollection<WorkflowAssociation>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowAssociationCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public virtual WorkflowAssociation GetById(Guid associationId)
	{
		ClientRuntimeContext context = base.Context;
		return new WorkflowAssociation(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { associationId }));
	}

	[Remote]
	public WorkflowAssociation Add(WorkflowAssociationCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && parameters == null)
		{
			throw ClientUtility.CreateArgumentNullException("parameters");
		}
		WorkflowAssociation workflowAssociation = new WorkflowAssociation(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		workflowAssociation.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(workflowAssociation.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, workflowAssociation);
		context.AddQuery(objectIdentityQuery);
		AddChild(workflowAssociation);
		workflowAssociation.InitFromCreationInformation(parameters);
		return workflowAssociation;
	}

	[Remote]
	public WorkflowAssociation GetByName(string name)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, WorkflowAssociation> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByName", out var value))
		{
			dictionary = (Dictionary<string, WorkflowAssociation>)value;
		}
		else
		{
			dictionary = new Dictionary<string, WorkflowAssociation>();
			base.ObjectData.MethodReturnObjects["GetByName"] = dictionary;
		}
		WorkflowAssociation value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(name, out value2))
		{
			return value2;
		}
		value2 = new WorkflowAssociation(context, new ObjectPathMethod(context, base.Path, "GetByName", new object[1] { name }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[name] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}
}
