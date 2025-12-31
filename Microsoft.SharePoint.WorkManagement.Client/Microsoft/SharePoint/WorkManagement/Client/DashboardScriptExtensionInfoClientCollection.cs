using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.DashboardScriptExtensionInfoClientCollection", ServerTypeId = "{03644911-e5e9-4504-9f73-85d50b9dd6a0}")]
public sealed class DashboardScriptExtensionInfoClientCollection : ClientObjectCollection<DashboardScriptExtensionInfo>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public DashboardScriptExtensionInfoClientCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
