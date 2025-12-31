using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RequestVariable", ServerTypeId = "{5806d374-4904-49e9-a73f-3265ee2e06c6}")]
public sealed class RequestVariable : ClientObject
{
	[Remote]
	public string Value
	{
		get
		{
			CheckUninitializedProperty("Value");
			return (string)base.ObjectData.Properties["Value"];
		}
	}

	public RequestVariable(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{5806d374-4904-49e9-a73f-3265ee2e06c6}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RequestVariable(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		string text;
		if ((text = peekedName) != null && text == "Value")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Value"] = reader.ReadString();
		}
		return flag;
	}

	[Remote]
	public void Append(string value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Append", new object[1] { value });
		context.AddQuery(query);
	}

	[Remote]
	public void Set(string value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Set", new object[1] { value });
		context.AddQuery(query);
	}
}
