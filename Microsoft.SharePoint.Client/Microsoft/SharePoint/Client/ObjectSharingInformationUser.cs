using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ObjectSharingInformationUser", ServerTypeId = "{f7b7fe66-58a7-4843-882d-99af0d97992b}")]
public class ObjectSharingInformationUser : ClientObject
{
	[Remote]
	public string CustomRoleNames
	{
		get
		{
			CheckUninitializedProperty("CustomRoleNames");
			return (string)base.ObjectData.Properties["CustomRoleNames"];
		}
	}

	[Remote]
	public string Department
	{
		get
		{
			CheckUninitializedProperty("Department");
			return (string)base.ObjectData.Properties["Department"];
		}
	}

	[Remote]
	public string Email
	{
		get
		{
			CheckUninitializedProperty("Email");
			return (string)base.ObjectData.Properties["Email"];
		}
	}

	[Remote]
	public bool HasEditPermission
	{
		get
		{
			CheckUninitializedProperty("HasEditPermission");
			return (bool)base.ObjectData.Properties["HasEditPermission"];
		}
	}

	[Remote]
	public bool HasViewPermission
	{
		get
		{
			CheckUninitializedProperty("HasViewPermission");
			return (bool)base.ObjectData.Properties["HasViewPermission"];
		}
	}

	[Remote]
	public int Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (int)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public bool IsDomainGroup
	{
		get
		{
			CheckUninitializedProperty("IsDomainGroup");
			return (bool)base.ObjectData.Properties["IsDomainGroup"];
		}
	}

	[Remote]
	public bool IsMemberOfGroup
	{
		get
		{
			CheckUninitializedProperty("IsMemberOfGroup");
			return (bool)base.ObjectData.Properties["IsMemberOfGroup"];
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
	}

	[Remote]
	public string JobTitle
	{
		get
		{
			CheckUninitializedProperty("JobTitle");
			return (string)base.ObjectData.Properties["JobTitle"];
		}
	}

	[Remote]
	public string LoginName
	{
		get
		{
			CheckUninitializedProperty("LoginName");
			return (string)base.ObjectData.Properties["LoginName"];
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
	}

	[Remote]
	public string Picture
	{
		get
		{
			CheckUninitializedProperty("Picture");
			return (string)base.ObjectData.Properties["Picture"];
		}
	}

	[Remote]
	public Principal Principal
	{
		get
		{
			Principal principal;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Principal", out var value))
			{
				principal = (Principal)value;
			}
			else
			{
				principal = new Principal(base.Context, new ObjectPathProperty(base.Context, base.Path, "Principal"));
				base.ObjectData.ClientObjectProperties["Principal"] = principal;
			}
			return principal;
		}
	}

	[Remote]
	public string SipAddress
	{
		get
		{
			CheckUninitializedProperty("SipAddress");
			return (string)base.ObjectData.Properties["SipAddress"];
		}
	}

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
	public ObjectSharingInformationUser(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CustomRoleNames":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CustomRoleNames"] = reader.ReadString();
			break;
		case "Department":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Department"] = reader.ReadString();
			break;
		case "Email":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Email"] = reader.ReadString();
			break;
		case "HasEditPermission":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasEditPermission"] = reader.ReadBoolean();
			break;
		case "HasViewPermission":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasViewPermission"] = reader.ReadBoolean();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		case "IsDomainGroup":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsDomainGroup"] = reader.ReadBoolean();
			break;
		case "IsMemberOfGroup":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsMemberOfGroup"] = reader.ReadBoolean();
			break;
		case "IsSiteAdmin":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSiteAdmin"] = reader.ReadBoolean();
			break;
		case "JobTitle":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["JobTitle"] = reader.ReadString();
			break;
		case "LoginName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LoginName"] = reader.ReadString();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "Picture":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Picture"] = reader.ReadString();
			break;
		case "Principal":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Principal", Principal, reader);
			Principal.FromJson(reader);
			break;
		case "SipAddress":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SipAddress"] = reader.ReadString();
			break;
		case "User":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("User", User, reader);
			User.FromJson(reader);
			break;
		}
		return flag;
	}
}
