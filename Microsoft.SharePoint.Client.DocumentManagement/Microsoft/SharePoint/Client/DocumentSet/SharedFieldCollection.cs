using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DocumentSet;

[ScriptType("SP.DocumentSet.SharedFieldCollection", ServerTypeId = "{8f34cab0-298c-42ed-bf09-46357c7e9b15}")]
public class SharedFieldCollection : ClientObjectCollection<Field>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public SharedFieldCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void Add(Field fld)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Add", new object[1] { fld });
		context.AddQuery(query);
	}

	[Remote]
	public void Remove(Field fld)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Remove", new object[1] { fld });
		context.AddQuery(query);
	}
}
