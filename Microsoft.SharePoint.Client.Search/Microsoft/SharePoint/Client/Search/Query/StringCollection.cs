using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.StringCollection", ServerTypeId = "{17c6c8ba-c570-4db1-993a-fbacf4e4ef07}")]
public sealed class StringCollection : ClientObjectCollection<string>
{
	public StringCollection(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{17c6c8ba-c570-4db1-993a-fbacf4e4ef07}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public StringCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void Add(string property)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Add", new object[1] { property });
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
