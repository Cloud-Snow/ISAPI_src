using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.ChangedGroup", ServerTypeId = "{d294c9ca-4667-44e4-8c6e-3eb510baa358}")]
public sealed class ChangedGroup : ChangedItem
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ChangedGroup(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
