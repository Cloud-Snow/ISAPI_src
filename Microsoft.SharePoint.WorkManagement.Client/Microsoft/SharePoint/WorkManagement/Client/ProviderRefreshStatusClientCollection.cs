using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.ProviderRefreshStatusClientCollection", ServerTypeId = "{934100a6-c55c-4cb5-be34-e723029fc017}")]
public sealed class ProviderRefreshStatusClientCollection : ClientObjectCollection<ProviderRefreshStatus>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProviderRefreshStatusClientCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
