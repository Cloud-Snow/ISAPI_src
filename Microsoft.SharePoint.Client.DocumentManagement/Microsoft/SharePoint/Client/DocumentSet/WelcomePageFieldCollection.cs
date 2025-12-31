using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DocumentSet;

[ScriptType("SP.DocumentSet.WelcomePageFieldCollection", ServerTypeId = "{d9662ecf-16a1-4530-84ea-029e69ff60aa}")]
public class WelcomePageFieldCollection : ClientObjectCollection<Field>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WelcomePageFieldCollection(ClientRuntimeContext context, ObjectPath objectPath)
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
	public void Remove(Guid fieldId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Remove", new object[1] { fieldId });
		context.AddQuery(query);
	}
}
