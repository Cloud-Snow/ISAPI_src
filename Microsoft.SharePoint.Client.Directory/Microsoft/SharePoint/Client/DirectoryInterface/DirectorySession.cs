using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.DirectorySession", ServerTypeId = "{cfe599aa-1c26-4f4f-b474-17778e42e003}")]
public class DirectorySession : ClientObject
{
	[Remote]
	public DirectorySessionOptions SessionOptions
	{
		get
		{
			CheckUninitializedProperty("SessionOptions");
			return (DirectorySessionOptions)base.ObjectData.Properties["SessionOptions"];
		}
		set
		{
			base.ObjectData.Properties["SessionOptions"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SessionOptions", value));
			}
		}
	}

	public DirectorySession(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{cfe599aa-1c26-4f4f-b474-17778e42e003}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public DirectorySession(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "SessionOptions")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SessionOptions"] = reader.ReadEnum<DirectorySessionOptions>();
		}
		return flag;
	}

	[Remote]
	public Group GetGroup(Guid groupId, bool loadMembersAndOwners)
	{
		ClientRuntimeContext context = base.Context;
		return new Group(context, new ObjectPathMethod(context, base.Path, "GetGroup", new object[2] { groupId, loadMembersAndOwners }));
	}

	[Remote]
	public ClientResult<bool> GroupExists(string propertyName, object propertyValue)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GroupExists", new object[2] { propertyName, propertyValue });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public Group CreateGroup()
	{
		ClientRuntimeContext context = base.Context;
		return new Group(context, new ObjectPathMethod(context, base.Path, "CreateGroup", null));
	}

	[Remote]
	public void RemoveGroup(Guid groupId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "RemoveGroup", new object[1] { groupId });
		context.AddQuery(query);
	}

	[Remote]
	public User GetSharePointDataForUser(Guid userId)
	{
		ClientRuntimeContext context = base.Context;
		return new User(context, new ObjectPathMethod(context, base.Path, "GetSharePointDataForUser", new object[1] { userId }));
	}

	[Remote]
	public User GetUser(Guid userId, UserRequestSchema requestSchema)
	{
		ClientRuntimeContext context = base.Context;
		return new User(context, new ObjectPathMethod(context, base.Path, "GetUser", new object[2] { userId, requestSchema }));
	}

	[Remote]
	public ClientObjectList<User> GetUsers(IList<Guid> userIds, UserRequestSchema requestSchema)
	{
		ClientRuntimeContext context = base.Context;
		return new ClientObjectList<User>(context, new ObjectPathMethod(context, base.Path, "GetUsers", new object[2] { userIds, requestSchema }));
	}

	[Remote]
	public ClientResult<bool> UserExists(string propertyName, object propertyValue)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "UserExists", new object[2] { propertyName, propertyValue });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Guid> GetUserId(string propertyName, object propertyValue)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetUserId", new object[2] { propertyName, propertyValue });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Guid> GetGuestUserId(string email)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetGuestUserId", new object[1] { email });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public User GetGraphUser(string principalName)
	{
		ClientRuntimeContext context = base.Context;
		return new User(context, new ObjectPathMethod(context, base.Path, "GetGraphUser", new object[1] { principalName }));
	}
}
