using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.LocationUpdateResultClientCollection", ServerTypeId = "{adc959fa-e5e6-4575-a998-a00ce60a9201}")]
public sealed class LocationUpdateResultClientCollection : ClientObjectCollection<LocationUpdateResult>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public LocationUpdateResultClientCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
