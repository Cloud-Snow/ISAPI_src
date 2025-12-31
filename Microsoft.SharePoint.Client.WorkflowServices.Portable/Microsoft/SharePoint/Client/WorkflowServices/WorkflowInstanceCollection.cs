using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WorkflowServices;

[ScriptType("SP.WorkflowServices.WorkflowInstanceCollection", ServerTypeId = "{aec0fe18-f5e5-4c65-a9d3-550b4169b1bb}")]
public class WorkflowInstanceCollection : ClientObjectCollection<WorkflowInstance>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowInstanceCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
