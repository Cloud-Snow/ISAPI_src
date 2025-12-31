using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.User", ServerTypeId = "{ae70d2a4-ec46-4ed9-9b1e-9d0245754463}")]
public sealed class User : Principal
{
	[Remote]
	public string Email
	{
		get
		{
			CheckUninitializedProperty("Email");
			return (string)base.ObjectData.Properties["Email"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value == null)
				{
					throw ClientUtility.CreateArgumentNullException("value");
				}
				if (value != null && value.Length > 255)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["Email"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Email", value));
			}
		}
	}

	[Remote]
	public GroupCollection Groups
	{
		get
		{
			GroupCollection groupCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Groups", out var value))
			{
				groupCollection = (GroupCollection)value;
			}
			else
			{
				groupCollection = new GroupCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Groups"));
				base.ObjectData.ClientObjectProperties["Groups"] = groupCollection;
			}
			return groupCollection;
		}
	}

	[Remote]
	public bool IsShareByEmailGuestUser
	{
		get
		{
			CheckUninitializedProperty("IsShareByEmailGuestUser");
			return (bool)base.ObjectData.Properties["IsShareByEmailGuestUser"];
		}
	}

	[Remote]
	public bool IsSiteAdmin
	{
		get
		{
			CheckUninitializedProperty("IsSiteAdmin");
			return (bool)base.ObjectData.Properties["IsSiteAdmin"];
		}
		set
		{
			base.ObjectData.Properties["IsSiteAdmin"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsSiteAdmin", value));
			}
		}
	}

	[Remote]
	public UserIdInfo UserId
	{
		get
		{
			CheckUninitializedProperty("UserId");
			return (UserIdInfo)base.ObjectData.Properties["UserId"];
		}
	}

	internal void InitFromCreationInformation(UserCreationInformation creation)
	{
		if (creation != null)
		{
			base.ObjectData.Properties["Email"] = creation.Email;
			base.ObjectData.Properties["LoginName"] = creation.LoginName;
			base.ObjectData.Properties["Title"] = creation.Title;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public User(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Email":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Email"] = reader.ReadString();
			break;
		case "Groups":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Groups", Groups, reader);
			Groups.FromJson(reader);
			break;
		case "IsShareByEmailGuestUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsShareByEmailGuestUser"] = reader.ReadBoolean();
			break;
		case "IsSiteAdmin":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSiteAdmin"] = reader.ReadBoolean();
			break;
		case "UserId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UserId"] = reader.Read<UserIdInfo>();
			break;
		}
		return flag;
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}
}
