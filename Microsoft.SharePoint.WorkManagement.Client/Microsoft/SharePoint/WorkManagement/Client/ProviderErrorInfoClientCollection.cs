using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.ProviderErrorInfoClientCollection", ServerTypeId = "{8d2243e2-6f6f-47f1-a0ca-97dba1d8aa25}")]
public sealed class ProviderErrorInfoClientCollection : ClientObjectCollection<ProviderErrorInfo>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProviderErrorInfoClientCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
