using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RequestUserContext", ServerTypeId = "{56e4c4bc-9c90-400c-8efd-940e74794e3a}")]
public class RequestUserContext : ClientObject
{
	[Remote]
	public User User
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("User", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "User"));
				base.ObjectData.ClientObjectProperties["User"] = user;
			}
			return user;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RequestUserContext(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "User")
		{
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("User", User, reader);
			User.FromJson(reader);
		}
		return flag;
	}

	[Remote]
	public static RequestUserContext GetCurrent(ClientRuntimeContext Context)
	{
		object value = null;
		if (!Context.StaticObjects.TryGetValue("Microsoft$SharePoint$SPRequestUserContext$Current", out value))
		{
			value = new RequestUserContext(Context, new ObjectPathStaticProperty(Context, "{56e4c4bc-9c90-400c-8efd-940e74794e3a}", "Current"));
			Context.StaticObjects["Microsoft$SharePoint$SPRequestUserContext$Current"] = value;
		}
		return (RequestUserContext)value;
	}
}
