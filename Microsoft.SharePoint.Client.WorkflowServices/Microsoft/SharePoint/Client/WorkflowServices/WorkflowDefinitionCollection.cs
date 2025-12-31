using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WorkflowServices;

[ScriptType("SP.WorkflowServices.WorkflowDefinitionCollection", ServerTypeId = "{66f013c8-f126-4f84-bc22-8fd0e9a3e7d3}")]
public class WorkflowDefinitionCollection : ClientObjectCollection<WorkflowDefinition>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowDefinitionCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void Sort()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Sort", null);
		context.AddQuery(query);
	}
}
