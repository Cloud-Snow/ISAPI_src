using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.SortCollection", ServerTypeId = "{f5a89f94-db5d-4abe-b9ec-dc6b306df93e}")]
public sealed class SortCollection : ClientObjectCollection<Sort>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public SortCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void Add(string strProperty, SortDirection direction)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Add", new object[2] { strProperty, direction });
		context.AddQuery(query);
	}

	[Remote]
	public void Clear()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Clear", null);
		context.AddQuery(query);
	}
}
