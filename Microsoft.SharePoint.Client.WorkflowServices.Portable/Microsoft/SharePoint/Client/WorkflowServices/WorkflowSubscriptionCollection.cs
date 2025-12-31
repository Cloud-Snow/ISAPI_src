using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WorkflowServices;

[ScriptType("SP.WorkflowServices.WorkflowSubscriptionCollection", ServerTypeId = "{d185ede6-c3c3-4d37-9e8c-2382deb37707}")]
public class WorkflowSubscriptionCollection : ClientObjectCollection<WorkflowSubscription>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowSubscriptionCollection(ClientRuntimeContext context, ObjectPath objectPath)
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
