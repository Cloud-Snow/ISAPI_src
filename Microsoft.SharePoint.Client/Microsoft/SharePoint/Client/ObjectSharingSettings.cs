using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ObjectSharingSettings", ServerTypeId = "{9ca08afe-29fa-4faf-86af-5bcb06e41969}")]
public class ObjectSharingSettings : ClientObject
{
	[Remote]
	public bool AccessRequestMode
	{
		get
		{
			CheckUninitializedProperty("AccessRequestMode");
			return (bool)base.ObjectData.Properties["AccessRequestMode"];
		}
	}

	[Remote]
	public bool CanCurrentUserManageOrganizationReadonlyLink
	{
		get
		{
			CheckUninitializedProperty("CanCurrentUserManageOrganizationReadonlyLink");
			return (bool)base.ObjectData.Properties["CanCurrentUserManageOrganizationReadonlyLink"];
		}
	}

	[Remote]
	public bool CanCurrentUserManageOrganizationReadWriteLink
	{
		get
		{
			CheckUninitializedProperty("CanCurrentUserManageOrganizationReadWriteLink");
			return (bool)base.ObjectData.Properties["CanCurrentUserManageOrganizationReadWriteLink"];
		}
	}

	[Remote]
	public bool CanCurrentUserManageReadonlyLink
	{
		get
		{
			CheckUninitializedProperty("CanCurrentUserManageReadonlyLink");
			return (bool)base.ObjectData.Properties["CanCurrentUserManageReadonlyLink"];
		}
	}

	[Remote]
	public bool CanCurrentUserManageReadWriteLink
	{
		get
		{
			CheckUninitializedProperty("CanCurrentUserManageReadWriteLink");
			return (bool)base.ObjectData.Properties["CanCurrentUserManageReadWriteLink"];
		}
	}

	[Remote]
	public bool CanCurrentUserRetrieveOrganizationReadonlyLink
	{
		get
		{
			CheckUninitializedProperty("CanCurrentUserRetrieveOrganizationReadonlyLink");
			return (bool)base.ObjectData.Properties["CanCurrentUserRetrieveOrganizationReadonlyLink"];
		}
	}

	[Remote]
	public bool CanCurrentUserRetrieveOrganizationReadWriteLink
	{
		get
		{
			CheckUninitializedProperty("CanCurrentUserRetrieveOrganizationReadWriteLink");
			return (bool)base.ObjectData.Properties["CanCurrentUserRetrieveOrganizationReadWriteLink"];
		}
	}

	[Remote]
	public bool CanCurrentUserRetrieveReadonlyLink
	{
		get
		{
			CheckUninitializedProperty("CanCurrentUserRetrieveReadonlyLink");
			return (bool)base.ObjectData.Properties["CanCurrentUserRetrieveReadonlyLink"];
		}
	}

	[Remote]
	public bool CanCurrentUserRetrieveReadWriteLink
	{
		get
		{
			CheckUninitializedProperty("CanCurrentUserRetrieveReadWriteLink");
			return (bool)base.ObjectData.Properties["CanCurrentUserRetrieveReadWriteLink"];
		}
	}

	[Remote]
	public bool CanCurrentUserShareExternally
	{
		get
		{
			CheckUninitializedProperty("CanCurrentUserShareExternally");
			return (bool)base.ObjectData.Properties["CanCurrentUserShareExternally"];
		}
	}

	[Remote]
	public bool CanCurrentUserShareInternally
	{
		get
		{
			CheckUninitializedProperty("CanCurrentUserShareInternally");
			return (bool)base.ObjectData.Properties["CanCurrentUserShareInternally"];
		}
	}

	[Remote]
	public bool CanSendEmail
	{
		get
		{
			CheckUninitializedProperty("CanSendEmail");
			return (bool)base.ObjectData.Properties["CanSendEmail"];
		}
	}

	[Remote]
	public bool CanSendLink
	{
		get
		{
			CheckUninitializedProperty("CanSendLink");
			return (bool)base.ObjectData.Properties["CanSendLink"];
		}
	}

	[Remote]
	public bool CanShareFolder
	{
		get
		{
			CheckUninitializedProperty("CanShareFolder");
			return (bool)base.ObjectData.Properties["CanShareFolder"];
		}
	}

	[Remote]
	public IDictionary<string, string> GroupsList
	{
		get
		{
			CheckUninitializedProperty("GroupsList");
			return (IDictionary<string, string>)base.ObjectData.Properties["GroupsList"];
		}
	}

	[Remote]
	public bool HasEditRole
	{
		get
		{
			CheckUninitializedProperty("HasEditRole");
			return (bool)base.ObjectData.Properties["HasEditRole"];
		}
	}

	[Remote]
	public bool HasReadRole
	{
		get
		{
			CheckUninitializedProperty("HasReadRole");
			return (bool)base.ObjectData.Properties["HasReadRole"];
		}
	}

	[Remote]
	public string InheritingWebLink
	{
		get
		{
			CheckUninitializedProperty("InheritingWebLink");
			return (string)base.ObjectData.Properties["InheritingWebLink"];
		}
	}

	[Remote]
	public bool IsGuestUser
	{
		get
		{
			CheckUninitializedProperty("IsGuestUser");
			return (bool)base.ObjectData.Properties["IsGuestUser"];
		}
	}

	[Remote]
	public bool IsPictureLibrary
	{
		get
		{
			CheckUninitializedProperty("IsPictureLibrary");
			return (bool)base.ObjectData.Properties["IsPictureLibrary"];
		}
	}

	[Remote]
	public bool IsUserSiteAdmin
	{
		get
		{
			CheckUninitializedProperty("IsUserSiteAdmin");
			return (bool)base.ObjectData.Properties["IsUserSiteAdmin"];
		}
	}

	[Remote]
	public string ItemId
	{
		get
		{
			CheckUninitializedProperty("ItemId");
			return (string)base.ObjectData.Properties["ItemId"];
		}
	}

	[Remote]
	public string ItemName
	{
		get
		{
			CheckUninitializedProperty("ItemName");
			return (string)base.ObjectData.Properties["ItemName"];
		}
	}

	[Remote]
	public string ItemUrl
	{
		get
		{
			CheckUninitializedProperty("ItemUrl");
			return (string)base.ObjectData.Properties["ItemUrl"];
		}
	}

	[Remote]
	public Guid ListId
	{
		get
		{
			CheckUninitializedProperty("ListId");
			return (Guid)base.ObjectData.Properties["ListId"];
		}
	}

	[Remote]
	public ObjectSharingInformation ObjectSharingInformation
	{
		get
		{
			ObjectSharingInformation objectSharingInformation;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ObjectSharingInformation", out var value))
			{
				objectSharingInformation = (ObjectSharingInformation)value;
			}
			else
			{
				objectSharingInformation = new ObjectSharingInformation(base.Context, new ObjectPathProperty(base.Context, base.Path, "ObjectSharingInformation"));
				base.ObjectData.ClientObjectProperties["ObjectSharingInformation"] = objectSharingInformation;
			}
			return objectSharingInformation;
		}
	}

	[Remote]
	public bool PermissionsOnlyMode
	{
		get
		{
			CheckUninitializedProperty("PermissionsOnlyMode");
			return (bool)base.ObjectData.Properties["PermissionsOnlyMode"];
		}
	}

	[Remote]
	public IDictionary<string, string> Roles
	{
		get
		{
			CheckUninitializedProperty("Roles");
			return (IDictionary<string, string>)base.ObjectData.Properties["Roles"];
		}
	}

	[Remote]
	public bool ShareByEmailEnabled
	{
		get
		{
			CheckUninitializedProperty("ShareByEmailEnabled");
			return (bool)base.ObjectData.Properties["ShareByEmailEnabled"];
		}
	}

	[Remote]
	public SharePointSharingSettings SharePointSettings
	{
		get
		{
			SharePointSharingSettings sharePointSharingSettings;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SharePointSettings", out var value))
			{
				sharePointSharingSettings = (SharePointSharingSettings)value;
			}
			else
			{
				sharePointSharingSettings = new SharePointSharingSettings(base.Context, new ObjectPathProperty(base.Context, base.Path, "SharePointSettings"));
				base.ObjectData.ClientObjectProperties["SharePointSettings"] = sharePointSharingSettings;
			}
			return sharePointSharingSettings;
		}
	}

	[Remote]
	public SharingPermissionInformationCollection SharingPermissions
	{
		get
		{
			SharingPermissionInformationCollection sharingPermissionInformationCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SharingPermissions", out var value))
			{
				sharingPermissionInformationCollection = (SharingPermissionInformationCollection)value;
			}
			else
			{
				sharingPermissionInformationCollection = new SharingPermissionInformationCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "SharingPermissions"));
				base.ObjectData.ClientObjectProperties["SharingPermissions"] = sharingPermissionInformationCollection;
			}
			return sharingPermissionInformationCollection;
		}
	}

	[Remote]
	public bool ShowExternalSharingWarning
	{
		get
		{
			CheckUninitializedProperty("ShowExternalSharingWarning");
			return (bool)base.ObjectData.Properties["ShowExternalSharingWarning"];
		}
	}

	[Remote]
	public IDictionary<string, string> SimplifiedRoles
	{
		get
		{
			CheckUninitializedProperty("SimplifiedRoles");
			return (IDictionary<string, string>)base.ObjectData.Properties["SimplifiedRoles"];
		}
	}

	[Remote]
	public bool SupportsAclPropagation
	{
		get
		{
			CheckUninitializedProperty("SupportsAclPropagation");
			return (bool)base.ObjectData.Properties["SupportsAclPropagation"];
		}
	}

	[Remote]
	public string WebUrl
	{
		get
		{
			CheckUninitializedProperty("WebUrl");
			return (string)base.ObjectData.Properties["WebUrl"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ObjectSharingSettings(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AccessRequestMode":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AccessRequestMode"] = reader.ReadBoolean();
			break;
		case "CanCurrentUserManageOrganizationReadonlyLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCurrentUserManageOrganizationReadonlyLink"] = reader.ReadBoolean();
			break;
		case "CanCurrentUserManageOrganizationReadWriteLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCurrentUserManageOrganizationReadWriteLink"] = reader.ReadBoolean();
			break;
		case "CanCurrentUserManageReadonlyLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCurrentUserManageReadonlyLink"] = reader.ReadBoolean();
			break;
		case "CanCurrentUserManageReadWriteLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCurrentUserManageReadWriteLink"] = reader.ReadBoolean();
			break;
		case "CanCurrentUserRetrieveOrganizationReadonlyLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCurrentUserRetrieveOrganizationReadonlyLink"] = reader.ReadBoolean();
			break;
		case "CanCurrentUserRetrieveOrganizationReadWriteLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCurrentUserRetrieveOrganizationReadWriteLink"] = reader.ReadBoolean();
			break;
		case "CanCurrentUserRetrieveReadonlyLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCurrentUserRetrieveReadonlyLink"] = reader.ReadBoolean();
			break;
		case "CanCurrentUserRetrieveReadWriteLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCurrentUserRetrieveReadWriteLink"] = reader.ReadBoolean();
			break;
		case "CanCurrentUserShareExternally":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCurrentUserShareExternally"] = reader.ReadBoolean();
			break;
		case "CanCurrentUserShareInternally":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCurrentUserShareInternally"] = reader.ReadBoolean();
			break;
		case "CanSendEmail":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanSendEmail"] = reader.ReadBoolean();
			break;
		case "CanSendLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanSendLink"] = reader.ReadBoolean();
			break;
		case "CanShareFolder":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanShareFolder"] = reader.ReadBoolean();
			break;
		case "GroupsList":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GroupsList"] = reader.ReadDictionary<string>();
			break;
		case "HasEditRole":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasEditRole"] = reader.ReadBoolean();
			break;
		case "HasReadRole":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasReadRole"] = reader.ReadBoolean();
			break;
		case "InheritingWebLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["InheritingWebLink"] = reader.ReadString();
			break;
		case "IsGuestUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsGuestUser"] = reader.ReadBoolean();
			break;
		case "IsPictureLibrary":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsPictureLibrary"] = reader.ReadBoolean();
			break;
		case "IsUserSiteAdmin":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsUserSiteAdmin"] = reader.ReadBoolean();
			break;
		case "ItemId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemId"] = reader.ReadString();
			break;
		case "ItemName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemName"] = reader.ReadString();
			break;
		case "ItemUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemUrl"] = reader.ReadString();
			break;
		case "ListId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ListId"] = reader.ReadGuid();
			break;
		case "ObjectSharingInformation":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ObjectSharingInformation", ObjectSharingInformation, reader);
			ObjectSharingInformation.FromJson(reader);
			break;
		case "PermissionsOnlyMode":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PermissionsOnlyMode"] = reader.ReadBoolean();
			break;
		case "Roles":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Roles"] = reader.ReadDictionary<string>();
			break;
		case "ShareByEmailEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShareByEmailEnabled"] = reader.ReadBoolean();
			break;
		case "SharePointSettings":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SharePointSettings", SharePointSettings, reader);
			SharePointSettings.FromJson(reader);
			break;
		case "SharingPermissions":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SharingPermissions", SharingPermissions, reader);
			SharingPermissions.FromJson(reader);
			break;
		case "ShowExternalSharingWarning":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShowExternalSharingWarning"] = reader.ReadBoolean();
			break;
		case "SimplifiedRoles":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SimplifiedRoles"] = reader.ReadDictionary<string>();
			break;
		case "SupportsAclPropagation":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SupportsAclPropagation"] = reader.ReadBoolean();
			break;
		case "WebUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WebUrl"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
