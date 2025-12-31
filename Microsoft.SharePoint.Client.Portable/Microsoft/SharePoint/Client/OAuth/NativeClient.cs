using System.ComponentModel;

namespace Microsoft.SharePoint.Client.OAuth;

[ScriptType("SP.OAuth.NativeClient", ServerTypeId = "{5b5b3a87-6976-4485-96a7-55a324af6ce0}")]
public class NativeClient : ClientObject
{
	public NativeClient(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{5b5b3a87-6976-4485-96a7-55a324af6ce0}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public NativeClient(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void Authenticate()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Authenticate", null);
		context.AddQuery(query);
	}
}
