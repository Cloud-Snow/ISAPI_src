using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ObjectSharingInformation", ServerTypeId = "{e7dae9f6-8ca5-4286-92c8-61941d774c44}")]
public class ObjectSharingInformation : ClientObject
{
	[Remote]
	public string AnonymousEditLink
	{
		get
		{
			CheckUninitializedProperty("AnonymousEditLink");
			return (string)base.ObjectData.Properties["AnonymousEditLink"];
		}
	}

	[Remote]
	public string AnonymousViewLink
	{
		get
		{
			CheckUninitializedProperty("AnonymousViewLink");
			return (string)base.ObjectData.Properties["AnonymousViewLink"];
		}
	}

	[Remote]
	public bool CanBeShared
	{
		get
		{
			CheckUninitializedProperty("CanBeShared");
			return (bool)base.ObjectData.Properties["CanBeShared"];
		}
	}

	[Remote]
	public bool CanBeUnshared
	{
		get
		{
			CheckUninitializedProperty("CanBeUnshared");
			return (bool)base.ObjectData.Properties["CanBeUnshared"];
		}
	}

	[Remote]
	public bool CanManagePermissions
	{
		get
		{
			CheckUninitializedProperty("CanManagePermissions");
			return (bool)base.ObjectData.Properties["CanManagePermissions"];
		}
	}

	[Remote]
	public bool HasPendingAccessRequests
	{
		get
		{
			CheckUninitializedProperty("HasPendingAccessRequests");
			return (bool)base.ObjectData.Properties["HasPendingAccessRequests"];
		}
	}

	[Remote]
	public bool HasPermissionLevels
	{
		get
		{
			CheckUninitializedProperty("HasPermissionLevels");
			return (bool)base.ObjectData.Properties["HasPermissionLevels"];
		}
	}

	[Remote]
	public bool IsSharedWithCurrentUser
	{
		get
		{
			CheckUninitializedProperty("IsSharedWithCurrentUser");
			return (bool)base.ObjectData.Properties["IsSharedWithCurrentUser"];
		}
	}

	[Remote]
	public bool IsSharedWithGuest
	{
		get
		{
			CheckUninitializedProperty("IsSharedWithGuest");
			return (bool)base.ObjectData.Properties["IsSharedWithGuest"];
		}
	}

	[Remote]
	public bool IsSharedWithMany
	{
		get
		{
			CheckUninitializedProperty("IsSharedWithMany");
			return (bool)base.ObjectData.Properties["IsSharedWithMany"];
		}
	}

	[Remote]
	public bool IsSharedWithSecurityGroup
	{
		get
		{
			CheckUninitializedProperty("IsSharedWithSecurityGroup");
			return (bool)base.ObjectData.Properties["IsSharedWithSecurityGroup"];
		}
	}

	[Remote]
	public string PendingAccessRequestsLink
	{
		get
		{
			CheckUninitializedProperty("PendingAccessRequestsLink");
			return (string)base.ObjectData.Properties["PendingAccessRequestsLink"];
		}
	}

	[Remote]
	public ObjectSharingInformationUserCollection SharedWithUsersCollection
	{
		get
		{
			ObjectSharingInformationUserCollection objectSharingInformationUserCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SharedWithUsersCollection", out var value))
			{
				objectSharingInformationUserCollection = (ObjectSharingInformationUserCollection)value;
			}
			else
			{
				objectSharingInformationUserCollection = new ObjectSharingInformationUserCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "SharedWithUsersCollection"));
				base.ObjectData.ClientObjectProperties["SharedWithUsersCollection"] = objectSharingInformationUserCollection;
			}
			return objectSharingInformationUserCollection;
		}
	}

	[Remote]
	public IEnumerable<SharingLinkInfo> SharingLinks
	{
		get
		{
			CheckUninitializedProperty("SharingLinks");
			return (IEnumerable<SharingLinkInfo>)base.ObjectData.Properties["SharingLinks"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ObjectSharingInformation(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AnonymousEditLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AnonymousEditLink"] = reader.ReadString();
			break;
		case "AnonymousViewLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AnonymousViewLink"] = reader.ReadString();
			break;
		case "CanBeShared":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanBeShared"] = reader.ReadBoolean();
			break;
		case "CanBeUnshared":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanBeUnshared"] = reader.ReadBoolean();
			break;
		case "CanManagePermissions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanManagePermissions"] = reader.ReadBoolean();
			break;
		case "HasPendingAccessRequests":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasPendingAccessRequests"] = reader.ReadBoolean();
			break;
		case "HasPermissionLevels":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasPermissionLevels"] = reader.ReadBoolean();
			break;
		case "IsSharedWithCurrentUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSharedWithCurrentUser"] = reader.ReadBoolean();
			break;
		case "IsSharedWithGuest":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSharedWithGuest"] = reader.ReadBoolean();
			break;
		case "IsSharedWithMany":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSharedWithMany"] = reader.ReadBoolean();
			break;
		case "IsSharedWithSecurityGroup":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSharedWithSecurityGroup"] = reader.ReadBoolean();
			break;
		case "PendingAccessRequestsLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PendingAccessRequestsLink"] = reader.ReadString();
			break;
		case "SharedWithUsersCollection":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SharedWithUsersCollection", SharedWithUsersCollection, reader);
			SharedWithUsersCollection.FromJson(reader);
			break;
		case "SharingLinks":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SharingLinks"] = reader.ReadList<SharingLinkInfo>();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientObjectList<ObjectSharingInformationUser> GetSharedWithUsers()
	{
		ClientRuntimeContext context = base.Context;
		return new ClientObjectList<ObjectSharingInformationUser>(context, new ObjectPathMethod(context, base.Path, "GetSharedWithUsers", null));
	}

	[Remote]
	public static ObjectSharingInformation GetListItemSharingInformation(ClientRuntimeContext context, Guid listID, int itemID, bool excludeCurrentUser, bool excludeSiteAdmin, bool excludeSecurityGroups, bool retrieveAnonymousLinks, bool retrieveUserInfoDetails, bool checkForAccessRequests)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ObjectSharingInformation(context, new ObjectPathStaticMethod(context, "{e7dae9f6-8ca5-4286-92c8-61941d774c44}", "GetListItemSharingInformation", new object[8] { listID, itemID, excludeCurrentUser, excludeSiteAdmin, excludeSecurityGroups, retrieveAnonymousLinks, retrieveUserInfoDetails, checkForAccessRequests }));
	}

	[Remote]
	public static ObjectSharingInformation GetWebSharingInformation(ClientRuntimeContext context, bool excludeCurrentUser, bool excludeSiteAdmin, bool excludeSecurityGroups, bool retrieveAnonymousLinks, bool retrieveUserInfoDetails, bool checkForAccessRequests)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ObjectSharingInformation(context, new ObjectPathStaticMethod(context, "{e7dae9f6-8ca5-4286-92c8-61941d774c44}", "GetWebSharingInformation", new object[6] { excludeCurrentUser, excludeSiteAdmin, excludeSecurityGroups, retrieveAnonymousLinks, retrieveUserInfoDetails, checkForAccessRequests }));
	}

	[Remote]
	public static ObjectSharingInformation GetObjectSharingInformation(ClientRuntimeContext context, SecurableObject securableObject, bool excludeCurrentUser, bool excludeSiteAdmin, bool excludeSecurityGroups, bool retrieveAnonymousLinks, bool retrieveUserInfoDetails, bool checkForAccessRequests, bool retrievePermissionLevels)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ObjectSharingInformation(context, new ObjectPathStaticMethod(context, "{e7dae9f6-8ca5-4286-92c8-61941d774c44}", "GetObjectSharingInformation", new object[8] { securableObject, excludeCurrentUser, excludeSiteAdmin, excludeSecurityGroups, retrieveAnonymousLinks, retrieveUserInfoDetails, checkForAccessRequests, retrievePermissionLevels }));
	}

	[Remote]
	public static ObjectSharingInformation GetObjectSharingInformationByUrl(ClientRuntimeContext context, string objectUrl, bool excludeCurrentUser, bool excludeSiteAdmin, bool excludeSecurityGroups, bool retrieveAnonymousLinks, bool retrieveUserInfoDetails, bool checkForAccessRequests, bool retrievePermissionLevels)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ObjectSharingInformation(context, new ObjectPathStaticMethod(context, "{e7dae9f6-8ca5-4286-92c8-61941d774c44}", "GetObjectSharingInformationByUrl", new object[8] { objectUrl, excludeCurrentUser, excludeSiteAdmin, excludeSecurityGroups, retrieveAnonymousLinks, retrieveUserInfoDetails, checkForAccessRequests, retrievePermissionLevels }));
	}

	[Remote]
	public static ObjectSharingInformation GetObjectSharingInformation2(ClientRuntimeContext context, SecurableObject securableObject, bool excludeCurrentUser, bool excludeSiteAdmin, bool excludeSecurityGroups, bool retrieveAnonymousLinks, bool retrieveUserInfoDetails, bool checkForAccessRequests, bool retrievePermissionLevels, bool forceRetrievePermissionLevels)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ObjectSharingInformation(context, new ObjectPathStaticMethod(context, "{e7dae9f6-8ca5-4286-92c8-61941d774c44}", "GetObjectSharingInformation2", new object[9] { securableObject, excludeCurrentUser, excludeSiteAdmin, excludeSecurityGroups, retrieveAnonymousLinks, retrieveUserInfoDetails, checkForAccessRequests, retrievePermissionLevels, forceRetrievePermissionLevels }));
	}

	[Remote]
	public static ClientResult<UserSharingCapabilities> CanCurrentUserShare(ClientRuntimeContext context, string docId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{e7dae9f6-8ca5-4286-92c8-61941d774c44}", "CanCurrentUserShare", new object[1] { docId });
		context.AddQuery(clientAction);
		ClientResult<UserSharingCapabilities> clientResult = new ClientResult<UserSharingCapabilities>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<UserSharingCapabilities> CanCurrentUserShareRemote(ClientRuntimeContext context, string docId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{e7dae9f6-8ca5-4286-92c8-61941d774c44}", "CanCurrentUserShareRemote", new object[1] { docId });
		context.AddQuery(clientAction);
		ClientResult<UserSharingCapabilities> clientResult = new ClientResult<UserSharingCapabilities>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
