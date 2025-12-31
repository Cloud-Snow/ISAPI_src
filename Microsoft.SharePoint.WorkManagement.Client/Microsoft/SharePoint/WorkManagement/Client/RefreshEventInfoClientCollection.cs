using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.RefreshEventInfoClientCollection", ServerTypeId = "{d81ec1df-7f4b-4654-a46d-518ddeb9d674}")]
public sealed class RefreshEventInfoClientCollection : ClientObjectCollection<RefreshResult>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public RefreshEventInfoClientCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
