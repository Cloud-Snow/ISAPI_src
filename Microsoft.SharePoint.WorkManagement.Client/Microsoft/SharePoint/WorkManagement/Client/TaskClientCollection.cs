using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.TaskClientCollection", ServerTypeId = "{1a855a95-ee52-4a94-b0ab-7020dda6972a}")]
public sealed class TaskClientCollection : ClientObjectCollection<Task>
{
	public TaskClientCollection(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{1a855a95-ee52-4a94-b0ab-7020dda6972a}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TaskClientCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
