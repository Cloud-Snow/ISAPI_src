using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.Runtime;

[ScriptType("SP.BusinessData.Runtime.NotificationCallback", ServerTypeId = "{87d0a4ee-8341-4848-8078-5135a1357a9d}")]
public sealed class NotificationCallback : ClientObject
{
	[Remote]
	public string NotificationContext
	{
		get
		{
			CheckUninitializedProperty("NotificationContext");
			return (string)base.ObjectData.Properties["NotificationContext"];
		}
		set
		{
			base.ObjectData.Properties["NotificationContext"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NotificationContext", value));
			}
		}
	}

	[Remote]
	public string NotificationEndpoint
	{
		get
		{
			CheckUninitializedProperty("NotificationEndpoint");
			return (string)base.ObjectData.Properties["NotificationEndpoint"];
		}
	}

	[Remote]
	public string NotificationForwarderType
	{
		get
		{
			CheckUninitializedProperty("NotificationForwarderType");
			return (string)base.ObjectData.Properties["NotificationForwarderType"];
		}
		set
		{
			base.ObjectData.Properties["NotificationForwarderType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NotificationForwarderType", value));
			}
		}
	}

	public NotificationCallback(ClientRuntimeContext context, string notificationEndpoint)
		: this(context, new ObjectPathConstructor(context, "{87d0a4ee-8341-4848-8078-5135a1357a9d}", new object[1] { notificationEndpoint }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public NotificationCallback(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "NotificationContext":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NotificationContext"] = reader.ReadString();
			break;
		case "NotificationEndpoint":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NotificationEndpoint"] = reader.ReadString();
			break;
		case "NotificationForwarderType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NotificationForwarderType"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
