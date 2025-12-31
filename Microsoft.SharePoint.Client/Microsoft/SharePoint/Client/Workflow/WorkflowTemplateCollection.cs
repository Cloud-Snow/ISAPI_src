using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Workflow;

[ScriptType("SP.Workflow.WorkflowTemplateCollection", ServerTypeId = "{f64cc3d2-888a-43cc-b579-ef32f83338a4}")]
public class WorkflowTemplateCollection : ClientObjectCollection<WorkflowTemplate>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowTemplateCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public WorkflowTemplate GetById(Guid templateId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, WorkflowTemplate> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, WorkflowTemplate>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, WorkflowTemplate>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		WorkflowTemplate value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(templateId, out value2))
		{
			return value2;
		}
		value2 = new WorkflowTemplate(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { templateId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[templateId] = value2;
		}
		return value2;
	}

	[Remote]
	public WorkflowTemplate GetByName(string name)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && name == null)
		{
			throw ClientUtility.CreateArgumentNullException("name");
		}
		Dictionary<string, WorkflowTemplate> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByName", out var value))
		{
			dictionary = (Dictionary<string, WorkflowTemplate>)value;
		}
		else
		{
			dictionary = new Dictionary<string, WorkflowTemplate>();
			base.ObjectData.MethodReturnObjects["GetByName"] = dictionary;
		}
		WorkflowTemplate value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(name, out value2))
		{
			return value2;
		}
		value2 = new WorkflowTemplate(context, new ObjectPathMethod(context, base.Path, "GetByName", new object[1] { name }));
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
