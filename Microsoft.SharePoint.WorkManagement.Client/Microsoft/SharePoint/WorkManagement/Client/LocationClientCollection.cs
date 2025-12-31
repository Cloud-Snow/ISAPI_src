using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.LocationClientCollection", ServerTypeId = "{2f28e64c-57de-436f-b455-dcacfbae647c}")]
public sealed class LocationClientCollection : ClientObjectCollection<Location>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public LocationClientCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
