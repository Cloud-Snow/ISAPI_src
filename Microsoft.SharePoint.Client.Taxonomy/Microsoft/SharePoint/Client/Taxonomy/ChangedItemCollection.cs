using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.ChangedItemCollection", ServerTypeId = "{2d685e53-7f47-4a60-82f6-22c92177be4e}")]
public sealed class ChangedItemCollection : ClientObjectCollection<ChangedItem>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ChangedItemCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
