using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client.Sharing;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.SharingResult", ServerTypeId = "{aeb0dda7-3371-4e99-8063-9aff83bb44e6}")]
public class SharingResult : ClientObject
{
	[Remote]
	public string ErrorMessage
	{
		get
		{
			CheckUninitializedProperty("ErrorMessage");
			return (string)base.ObjectData.Properties["ErrorMessage"];
		}
	}

	[Remote]
	public GroupCollection GroupsSharedWith
	{
		get
		{
			GroupCollection groupCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("GroupsSharedWith", out var value))
			{
				groupCollection = (GroupCollection)value;
			}
			else
			{
				groupCollection = new GroupCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "GroupsSharedWith"));
				base.ObjectData.ClientObjectProperties["GroupsSharedWith"] = groupCollection;
			}
			return groupCollection;
		}
	}

	[Remote]
	public Group GroupUsersAddedTo
	{
		get
		{
			Group obj;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("GroupUsersAddedTo", out var value))
			{
				obj = (Group)value;
			}
			else
			{
				obj = new Group(base.Context, new ObjectPathProperty(base.Context, base.Path, "GroupUsersAddedTo"));
				base.ObjectData.ClientObjectProperties["GroupUsersAddedTo"] = obj;
			}
			return obj;
		}
	}

	[Remote]
	public string IconUrl
	{
		get
		{
			CheckUninitializedProperty("IconUrl");
			return (string)base.ObjectData.Properties["IconUrl"];
		}
	}

	[Remote]
	public IList<SPInvitationCreationResult> InvitedUsers
	{
		get
		{
			CheckUninitializedProperty("InvitedUsers");
			return (IList<SPInvitationCreationResult>)base.ObjectData.Properties["InvitedUsers"];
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
	public string PermissionsPageRelativeUrl
	{
		get
		{
			CheckUninitializedProperty("PermissionsPageRelativeUrl");
			return (string)base.ObjectData.Properties["PermissionsPageRelativeUrl"];
		}
	}

	[Remote]
	public SharingOperationStatusCode StatusCode
	{
		get
		{
			CheckUninitializedProperty("StatusCode");
			return (SharingOperationStatusCode)base.ObjectData.Properties["StatusCode"];
		}
	}

	[Remote]
	public IList<UserSharingResult> UniquelyPermissionedUsers
	{
		get
		{
			CheckUninitializedProperty("UniquelyPermissionedUsers");
			return (IList<UserSharingResult>)base.ObjectData.Properties["UniquelyPermissionedUsers"];
		}
	}

	[Remote]
	public string Url
	{
		get
		{
			CheckUninitializedProperty("Url");
			return (string)base.ObjectData.Properties["Url"];
		}
	}

	[Remote]
	public IList<UserSharingResult> UsersAddedToGroup
	{
		get
		{
			CheckUninitializedProperty("UsersAddedToGroup");
			return (IList<UserSharingResult>)base.ObjectData.Properties["UsersAddedToGroup"];
		}
	}

	[Remote]
	public SharingUserCollection UsersWithAccessRequests
	{
		get
		{
			SharingUserCollection sharingUserCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("UsersWithAccessRequests", out var value))
			{
				sharingUserCollection = (SharingUserCollection)value;
			}
			else
			{
				sharingUserCollection = new SharingUserCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "UsersWithAccessRequests"));
				base.ObjectData.ClientObjectProperties["UsersWithAccessRequests"] = sharingUserCollection;
			}
			return sharingUserCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SharingResult(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ErrorMessage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ErrorMessage"] = reader.ReadString();
			break;
		case "GroupsSharedWith":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("GroupsSharedWith", GroupsSharedWith, reader);
			GroupsSharedWith.FromJson(reader);
			break;
		case "GroupUsersAddedTo":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("GroupUsersAddedTo", GroupUsersAddedTo, reader);
			GroupUsersAddedTo.FromJson(reader);
			break;
		case "IconUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IconUrl"] = reader.ReadString();
			break;
		case "InvitedUsers":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["InvitedUsers"] = reader.ReadList<SPInvitationCreationResult>();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "PermissionsPageRelativeUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PermissionsPageRelativeUrl"] = reader.ReadString();
			break;
		case "StatusCode":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StatusCode"] = reader.ReadEnum<SharingOperationStatusCode>();
			break;
		case "UniquelyPermissionedUsers":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UniquelyPermissionedUsers"] = reader.ReadList<UserSharingResult>();
			break;
		case "Url":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Url"] = reader.ReadString();
			break;
		case "UsersAddedToGroup":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UsersAddedToGroup"] = reader.ReadList<UserSharingResult>();
			break;
		case "UsersWithAccessRequests":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("UsersWithAccessRequests", UsersWithAccessRequests, reader);
			UsersWithAccessRequests.FromJson(reader);
			break;
		}
		return flag;
	}
}
