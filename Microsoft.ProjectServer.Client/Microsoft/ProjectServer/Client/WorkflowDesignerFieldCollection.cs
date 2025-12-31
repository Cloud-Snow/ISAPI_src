using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a filtered collection of enterprise project custom fields that can be used in a workflow designer.</summary>
[ScriptType("PS.WorkflowDesignerFieldCollection", ServerTypeId = "{f6c78e12-490c-415b-9cda-0aaad4464a00}")]
public class WorkflowDesignerFieldCollection : ClientObjectCollection<WorkflowDesignerField>
{
	/// <summary>Creates an instance of the WorkflowDesignerFieldCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowDesignerFieldCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the workflow designer field that is specified by the <see cref="P:Microsoft.ProjectServer.Client.WorkflowDesignerField.Id" /> value.</summary>
	/// <returns>The workflow designer field.</returns>
	/// <param name="objectId">The string representation of the GUID for the workflow designer field.</param>
	[Remote]
	public WorkflowDesignerField GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, WorkflowDesignerField> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, WorkflowDesignerField>)value;
		}
		else
		{
			dictionary = new Dictionary<string, WorkflowDesignerField>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		WorkflowDesignerField value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new WorkflowDesignerField(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}
}
