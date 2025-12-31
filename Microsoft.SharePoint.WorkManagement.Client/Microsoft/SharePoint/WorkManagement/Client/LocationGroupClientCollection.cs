using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.LocationGroupClientCollection", ServerTypeId = "{25acd8c5-c100-45da-b4c5-2bf698f65649}")]
public sealed class LocationGroupClientCollection : ClientObjectCollection<Task>
{
	public LocationGroupClientCollection(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{25acd8c5-c100-45da-b4c5-2bf698f65649}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public LocationGroupClientCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
