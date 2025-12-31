using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.Group", ServerTypeId = "{5e587d92-700b-42f1-8855-64e909f07453}")]
public class Group : ClientObject
{
	[Remote]
	public string Alias
	{
		get
		{
			CheckUninitializedProperty("Alias");
			return (string)base.ObjectData.Properties["Alias"];
		}
		set
		{
			base.ObjectData.Properties["Alias"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Alias", value));
			}
		}
	}

	[Remote]
	public string CalendarUrl
	{
		get
		{
			CheckUninitializedProperty("CalendarUrl");
			return (string)base.ObjectData.Properties["CalendarUrl"];
		}
	}

	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
		set
		{
			base.ObjectData.Properties["Description"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Description", value));
			}
		}
	}

	[Remote]
	public int DirectoryObjectType
	{
		get
		{
			CheckUninitializedProperty("DirectoryObjectType");
			return (int)base.ObjectData.Properties["DirectoryObjectType"];
		}
	}

	[Remote]
	public string DisplayName
	{
		get
		{
			CheckUninitializedProperty("DisplayName");
			return (string)base.ObjectData.Properties["DisplayName"];
		}
		set
		{
			base.ObjectData.Properties["DisplayName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DisplayName", value));
			}
		}
	}

	[Remote]
	public string DocumentsUrl
	{
		get
		{
			CheckUninitializedProperty("DocumentsUrl");
			return (string)base.ObjectData.Properties["DocumentsUrl"];
		}
	}

	[Remote]
	public string EditGroupUrl
	{
		get
		{
			CheckUninitializedProperty("EditGroupUrl");
			return (string)base.ObjectData.Properties["EditGroupUrl"];
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public string InboxUrl
	{
		get
		{
			CheckUninitializedProperty("InboxUrl");
			return (string)base.ObjectData.Properties["InboxUrl"];
		}
	}

	[Remote]
	public bool IsPublic
	{
		get
		{
			CheckUninitializedProperty("IsPublic");
			return (bool)base.ObjectData.Properties["IsPublic"];
		}
		set
		{
			base.ObjectData.Properties["IsPublic"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsPublic", value));
			}
		}
	}

	[Remote]
	public string Mail
	{
		get
		{
			CheckUninitializedProperty("Mail");
			return (string)base.ObjectData.Properties["Mail"];
		}
		set
		{
			base.ObjectData.Properties["Mail"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Mail", value));
			}
		}
	}

	[Remote]
	public UserCollection Members
	{
		get
		{
			UserCollection userCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Members", out var value))
			{
				userCollection = (UserCollection)value;
			}
			else
			{
				userCollection = new UserCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Members"));
				base.ObjectData.ClientObjectProperties["Members"] = userCollection;
			}
			return userCollection;
		}
	}

	[Remote]
	public UserCollection Owners
	{
		get
		{
			UserCollection userCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Owners", out var value))
			{
				userCollection = (UserCollection)value;
			}
			else
			{
				userCollection = new UserCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Owners"));
				base.ObjectData.ClientObjectProperties["Owners"] = userCollection;
			}
			return userCollection;
		}
	}

	[Remote]
	public string PeopleUrl
	{
		get
		{
			CheckUninitializedProperty("PeopleUrl");
			return (string)base.ObjectData.Properties["PeopleUrl"];
		}
	}

	[Remote]
	public string PictureUrl
	{
		get
		{
			CheckUninitializedProperty("PictureUrl");
			return (string)base.ObjectData.Properties["PictureUrl"];
		}
	}

	[Remote]
	public string PrincipalName
	{
		get
		{
			CheckUninitializedProperty("PrincipalName");
			return (string)base.ObjectData.Properties["PrincipalName"];
		}
		set
		{
			base.ObjectData.Properties["PrincipalName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PrincipalName", value));
			}
		}
	}

	[Remote]
	public string SiteUrl
	{
		get
		{
			CheckUninitializedProperty("SiteUrl");
			return (string)base.ObjectData.Properties["SiteUrl"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Group(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Alias":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Alias"] = reader.ReadString();
			break;
		case "CalendarUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CalendarUrl"] = reader.ReadString();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "DirectoryObjectType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DirectoryObjectType"] = reader.ReadInt32();
			break;
		case "DisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayName"] = reader.ReadString();
			break;
		case "DocumentsUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DocumentsUrl"] = reader.ReadString();
			break;
		case "EditGroupUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EditGroupUrl"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "InboxUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["InboxUrl"] = reader.ReadString();
			break;
		case "IsPublic":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsPublic"] = reader.ReadBoolean();
			break;
		case "Mail":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Mail"] = reader.ReadString();
			break;
		case "Members":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Members", Members, reader);
			Members.FromJson(reader);
			break;
		case "Owners":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Owners", Owners, reader);
			Owners.FromJson(reader);
			break;
		case "PeopleUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PeopleUrl"] = reader.ReadString();
			break;
		case "PictureUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PictureUrl"] = reader.ReadString();
			break;
		case "PrincipalName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PrincipalName"] = reader.ReadString();
			break;
		case "SiteUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SiteUrl"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public void Commit(bool checkUniqueness)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Commit", new object[1] { checkUniqueness });
		context.AddQuery(query);
	}
}
