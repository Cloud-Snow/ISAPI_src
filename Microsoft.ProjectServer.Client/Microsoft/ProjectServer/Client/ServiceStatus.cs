using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.ServiceStatus", ServerTypeId = "{f256f605-bb33-4d62-b206-72a06a765075}")]
public class ServiceStatus : ClientObject
{
	[Remote]
	public bool IsDelegate
	{
		get
		{
			CheckUninitializedProperty("IsDelegate");
			return (bool)base.ObjectData.Properties["IsDelegate"];
		}
	}

	[Remote]
	public bool IsReadOnly
	{
		get
		{
			CheckUninitializedProperty("IsReadOnly");
			return (bool)base.ObjectData.Properties["IsReadOnly"];
		}
	}

	public ServiceStatus(ClientRuntimeContext context, ProjectServer server)
		: this(context, new ObjectPathConstructor(context, "{f256f605-bb33-4d62-b206-72a06a765075}", new object[1] { server }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ServiceStatus(ClientRuntimeContext context, ObjectPath objectPath)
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
		switch (peekedName)
		{
		case "IsDelegate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsDelegate"] = reader.ReadBoolean();
			break;
		case "IsReadOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsReadOnly"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}

	[Remote]
	public void StopDelegation()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "StopDelegation", null);
		context.AddQuery(query);
	}
}
