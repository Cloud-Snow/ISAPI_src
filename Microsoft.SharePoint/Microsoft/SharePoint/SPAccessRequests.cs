using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net;
using System.Text.RegularExpressions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint;

[ClientCallableType(ServerTypeId = "E7DAE9F6-8AA5-4B86-92C8-61941D774C44", Name = "AccessRequests")]
public static class SPAccessRequests
{
	[ClientCallable]
	public static void ChangeRequestStatus(int itemId, int newStatus, string convStr, string permType, int permissionLevel)
	{
		if (SPContext.Current == null || SPContext.Current.Web == null || itemId < 0 || newStatus < 0 || newStatus > 5 || (newStatus != 3 && ((permType != SPAccessRequestsUtility.Strings.roleDefinition && permType != SPAccessRequestsUtility.Strings.sharePointGroup) || permissionLevel < 0)))
		{
			throw new ArgumentException("Please check the arguments that you passed in");
		}
		SPAccessRequestsUtility.EnsureUserHasPermsForAccReqList(SPContext.Current.Web);
		if (!ChangeRequestStatus(itemId, newStatus, convStr, permType, permissionLevel, SPContext.Current.Web))
		{
			throw new InvalidOperationException();
		}
	}

	[ClientCallable]
	public static void ChangeRequestStatusBulk(List<int> requestIds, int newStatus)
	{
		if (SPContext.Current == null || SPContext.Current.Web == null || requestIds == null || requestIds.Count == 0 || newStatus < 0 || newStatus > 5)
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "AccessRequestsArgumentsExceptionMessage"));
		}
		SPAccessRequestsUtility.EnsureUserHasPermsForAccReqList(SPContext.Current.Web);
		foreach (int requestId in requestIds)
		{
			if (requestId < 0)
			{
				throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "AccessRequestsIvalidItemIdExceptionMessage"));
			}
		}
		bool flag = false;
		SPList arl = null;
		if (SPAccessRequestsUtility.TryGetAccessRequestList(SPContext.Current.Web, out arl))
		{
			SPListItemCollection itemsByManyIds = arl.GetItemsByManyIds(requestIds, (uint)requestIds.Count, cacheRowsetAndId: true);
			itemsByManyIds.BeginLoadData();
			try
			{
				SPUserCollection usersForRequests = GetUsersForRequests(arl, itemsByManyIds);
				SPGroupCollection groups = null;
				IEnumerable<SPRoleDefinition> roleDefs = null;
				if (newStatus != 3)
				{
					groups = GetGroupCollectionForRequests(arl, itemsByManyIds);
					int defaultRoleDefinitionId = -1;
					roleDefs = SPSharingPermissionsHelper.GetAssociatedRoleDefinitions(arl.ParentWeb, usePredefinedRoles: false, out defaultRoleDefinitionId);
				}
				foreach (SPListItem item in itemsByManyIds)
				{
					int valueAsInt = -1;
					if ((newStatus != 1 && newStatus != 2) || SPAccessRequestsUtility.TryParseValueAsInt(item[SPAccessRequestsUtility.FieldIds.PermissionLevelRequested], out valueAsInt))
					{
						UpdateItem(newStatus, null, string.Empty, (string)item[SPAccessRequestsUtility.FieldIds.PermissionType], valueAsInt, extendInvitation: false, null, arl, item, usersForRequests, groups, roleDefs);
						flag = true;
					}
				}
			}
			finally
			{
				itemsByManyIds.EndLoadData();
			}
		}
		if (!flag)
		{
			throw new InvalidOperationException();
		}
	}

	public static void AcceptInvitation(SPListItem invitation, SPUser guestUser)
	{
		SPAccessRequestsUtility.EnsureUserHasPermsForAccReqList(invitation.Web);
		int valueAsInt = -1;
		if (SPAccessRequestsUtility.TryParseValueAsInt(invitation[SPAccessRequestsUtility.FieldIds.PermissionLevelRequested], out valueAsInt))
		{
			ChangeRequestStatus(invitation.ID, 2, guestUser, string.Empty, (string)invitation[SPAccessRequestsUtility.FieldIds.PermissionType], valueAsInt, extendInvitation: false, null, invitation.Web);
			return;
		}
		throw new InvalidOperationException();
	}

	[ClientCallable]
	public static void UpdateConversation(int itemId, string convStr, SPWeb web)
	{
		SPAccessRequestsUtility.EnsureUserHasPermsForAccReqList(web);
		ChangeRequestStatus(itemId, -1, convStr, null, -1, web);
	}

	internal static bool ChangeRequestStatus(int itemId, int newStatus, SPUser reqForUser, string convStr, string permType, int permissionLevel, bool extendInvitation, string anonLinkType, SPWeb web, bool sendServerManagedNotification = true)
	{
		SPList arl = null;
		bool result = false;
		if (SPAccessRequestsUtility.TryGetAccessRequestList(web, out arl))
		{
			List<int> list = new List<int>();
			list.Add(itemId);
			SPListItemCollection itemsByManyIds = arl.GetItemsByManyIds(list, 1u, cacheRowsetAndId: true);
			if (itemsByManyIds != null && itemsByManyIds.Count == 1)
			{
				SPListItem request = itemsByManyIds[0];
				result = ChangeRequestStatusCore(newStatus, reqForUser, convStr, permType, permissionLevel, extendInvitation, anonLinkType, arl, request, sendServerManagedNotification);
			}
		}
		return result;
	}

	internal static bool ChangeRequestStatus(int itemId, int newStatus, string convStr, string permType, int permissionLevel, SPWeb web, bool sendServerManagedNotification = true)
	{
		return ChangeRequestStatus(itemId, newStatus, null, convStr, permType, permissionLevel, extendInvitation: false, null, web, sendServerManagedNotification);
	}

	internal static bool ChangeRequestStatus(int requestId, int newStatus, SPRoleDefinition roleDef, SPGroup group, AnonymousLinkType anonymousLinkType, SPWeb web, bool sendServerManagedNotification = true)
	{
		string empty = string.Empty;
		int num = -1;
		if (group != null)
		{
			num = group.ID;
			empty = SPAccessRequestsUtility.Strings.sharePointGroup;
		}
		else
		{
			if (roleDef == null)
			{
				throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "AccessRequestList_NoDefaultPermissionsSpecifiedForInvitations"));
			}
			num = roleDef.Id;
			empty = SPAccessRequestsUtility.Strings.roleDefinition;
		}
		return ChangeRequestStatus(requestId, newStatus, null, string.Empty, empty, num, extendInvitation: true, anonymousLinkType.ToString(), web, sendServerManagedNotification);
	}

	private static bool ChangeRequestStatusCore(int newStatus, SPUser reqFor, string convStr, string permType, int newPermissionLevel, bool extendInvitation, string anonLinkType, SPList accReqList, SPListItem request, bool sendServerManagedNotification = true)
	{
		bool result = false;
		if (request != null)
		{
			SPUserCollection usersForRequest = GetUsersForRequest(accReqList, request, reqFor);
			IEnumerable<SPRoleDefinition> roleDefs = null;
			SPGroupCollection groups = null;
			if (!string.IsNullOrEmpty(permType))
			{
				if (permType.Equals(SPAccessRequestsUtility.Strings.sharePointGroup))
				{
					groups = GetGroupCollectionForRequest(accReqList, permType, newPermissionLevel);
				}
				else
				{
					int defaultRoleDefinitionId = -1;
					roleDefs = SPSharingPermissionsHelper.GetAssociatedRoleDefinitions(accReqList.ParentWeb, usePredefinedRoles: false, out defaultRoleDefinitionId);
				}
			}
			UpdateItem(newStatus, reqFor, convStr, permType, newPermissionLevel, extendInvitation, anonLinkType, accReqList, request, usersForRequest, groups, roleDefs, sendServerManagedNotification);
			result = true;
		}
		return result;
	}

	private static SPGroupCollection GetGroupCollectionForRequests(SPList accReqList, SPListItemCollection items)
	{
		HashSet<int> hashSet = new HashSet<int>();
		foreach (SPListItem item in items)
		{
			AddGroupsNeededForRequest(hashSet, item);
		}
		SPGroupCollection result = null;
		if (hashSet.Count > 0)
		{
			int[] array = new int[hashSet.Count];
			hashSet.CopyTo(array, 0);
			result = accReqList.ParentWeb.SiteGroups.GetCollection(array);
		}
		return result;
	}

	private static SPGroupCollection GetGroupCollectionForRequest(SPList accReqList, string permType, int permissionLevel)
	{
		SPGroupCollection result = null;
		if (permType == SPAccessRequestsUtility.Strings.sharePointGroup)
		{
			List<int> list = new List<int>();
			list.Add(permissionLevel);
			if (list.Count > 0)
			{
				result = accReqList.ParentWeb.SiteGroups.GetCollection(list.ToArray());
			}
		}
		return result;
	}

	private static void AddGroupsNeededForRequest(HashSet<int> groupsNeeded, SPListItem item)
	{
		if (item[SPAccessRequestsUtility.FieldIds.PermissionType].Equals(SPAccessRequestsUtility.Strings.sharePointGroup))
		{
			object value = item[SPAccessRequestsUtility.FieldIds.PermissionLevelRequested];
			int valueAsInt = 0;
			if (SPAccessRequestsUtility.TryParseValueAsInt(value, out valueAsInt))
			{
				groupsNeeded.Add(valueAsInt);
			}
		}
	}

	private static SPUserCollection GetUsersForRequests(SPList accReqList, SPListItemCollection requestCollection)
	{
		HashSet<string> hashSet = new HashSet<string>();
		HashSet<int> hashSet2 = new HashSet<int>();
		foreach (SPListItem item in requestCollection)
		{
			GetUserIdFromRequest(item, hashSet2);
		}
		GetUserLoginNamesForRequests(hashSet2, hashSet, accReqList.ParentWeb.SiteUserInfoList);
		string[] array = new string[hashSet.Count];
		hashSet.CopyTo(array);
		return accReqList.ParentWeb.SiteUsers.GetCollection(array);
	}

	private static SPUserCollection GetUsersForRequest(SPList accReqList, SPListItem item, SPUser invitationUser)
	{
		HashSet<string> hashSet = new HashSet<string>();
		HashSet<int> hashSet2 = new HashSet<int>();
		GetUserIdFromRequest(item, hashSet2);
		GetUserLoginNamesForRequests(hashSet2, hashSet, accReqList.ParentWeb.SiteUserInfoList);
		if (invitationUser != null)
		{
			hashSet.Add(invitationUser.LoginName);
		}
		string[] array = new string[hashSet.Count];
		hashSet.CopyTo(array);
		return accReqList.ParentWeb.SiteUsers.GetCollection(array);
	}

	private static void GetUserIdFromRequest(SPListItem item, HashSet<int> userIdsHash)
	{
		int item2 = (int)item[SPAccessRequestsUtility.FieldIds.RequestedByUserId];
		int item3 = (int)item[SPAccessRequestsUtility.FieldIds.RequestedForUserId];
		userIdsHash.Add(item2);
		userIdsHash.Add(item3);
	}

	private static void GetUserLoginNamesForRequests(HashSet<int> userIds, HashSet<string> userLogins, SPList userInfoList)
	{
		List<int> list = new List<int>();
		foreach (int userId in userIds)
		{
			list.Add(userId);
		}
		SPListItemCollection itemsByManyIds = userInfoList.GetItemsByManyIds(list, (uint)userIds.Count, cacheRowsetAndId: true);
		foreach (SPListItem item in itemsByManyIds)
		{
			userLogins.Add((string)item[new Guid("bfc6f32c-668c-43c4-a903-847cca2f9b3c")]);
		}
	}

	private static void UpdateItem(int newStatus, SPUser reqFor, string convStr, string permType, int permissionLevel, bool extendInvitation, string anonLinkType, SPList accReqList, SPListItem item, SPUserCollection users, SPGroupCollection groups, IEnumerable<SPRoleDefinition> roleDefs, bool sendServerManagedNotification = true)
	{
		SPCachedItemEventProperties sPCachedItemEventProperties = new SPCachedItemEventProperties(item);
		sPCachedItemEventProperties.Site = accReqList.ParentWeb.Site;
		sPCachedItemEventProperties.Web = accReqList.ParentWeb;
		sPCachedItemEventProperties.List = accReqList;
		sPCachedItemEventProperties.SendInvitationEmail = sendServerManagedNotification;
		if (permissionLevel > 0)
		{
			sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.PermissionLevelRequested] = permissionLevel.ToString(CultureInfo.InvariantCulture);
		}
		if (!string.IsNullOrEmpty(permType))
		{
			sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.PermissionType] = permType;
		}
		if (!string.IsNullOrEmpty(convStr))
		{
			ULS.SendTraceTag(3549335u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPAccessRequests::UpdateItem - Update Access Request conversation start.");
			sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.Conversation] = convStr;
		}
		if (newStatus >= 0)
		{
			sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.Status] = newStatus.ToString(CultureInfo.InvariantCulture);
		}
		if (reqFor != null)
		{
			sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.RequestedForUserId] = reqFor.ID.ToString(CultureInfo.InvariantCulture);
		}
		if (extendInvitation)
		{
			sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.Status] = 0.ToString(CultureInfo.InvariantCulture);
			sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.Expires] = SPAccessRequestsUtility.GetExpiryDateForInvitations();
		}
		if (!string.IsNullOrEmpty(anonLinkType))
		{
			sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.AnonymousLinkType] = anonLinkType;
		}
		if (SPAccessRequestsOperationHandler.ItemUpdating(sPCachedItemEventProperties, users, groups, roleDefs))
		{
			int newStatus2;
			bool isStatusChanged = SPAccessRequestsOperationHandler.IsStatusChanging(sPCachedItemEventProperties, out newStatus2);
			if (permissionLevel > 0)
			{
				item[SPAccessRequestsUtility.FieldIds.PermissionLevelRequested] = sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.PermissionLevelRequested];
			}
			if (!string.IsNullOrEmpty(permType))
			{
				item[SPAccessRequestsUtility.FieldIds.PermissionType] = sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.PermissionType];
			}
			if (!string.IsNullOrEmpty(convStr))
			{
				item[SPAccessRequestsUtility.FieldIds.Conversation] = sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.Conversation];
			}
			if (newStatus >= 0)
			{
				item[SPAccessRequestsUtility.FieldIds.Status] = sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.Status];
			}
			if (reqFor != null)
			{
				item[SPAccessRequestsUtility.FieldIds.RequestedForUserId] = sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.RequestedForUserId];
			}
			if (extendInvitation)
			{
				item[SPAccessRequestsUtility.FieldIds.Status] = sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.Status];
				item[SPAccessRequestsUtility.FieldIds.Expires] = sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.Expires];
			}
			if (!string.IsNullOrEmpty(anonLinkType))
			{
				item[SPAccessRequestsUtility.FieldIds.AnonymousLinkType] = sPCachedItemEventProperties.AfterProperties[SPAccessRequestsUtility.FieldIds.AnonymousLinkType];
			}
			item.Update();
			AddItemActivityLogs(item, sPCachedItemEventProperties, (SPAccessRequestsUtility.StatusToInt)newStatus2, isStatusChanged, roleDefs);
			if (!string.IsNullOrEmpty(convStr))
			{
				ULS.SendTraceTag(3549336u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPAccessRequests::UpdateItem - Update Access Request conversation success.");
			}
			return;
		}
		throw new InvalidOperationException("The operation couldn't be completed. Please try again or contact your administrator.");
	}

	private static void AddItemActivityLogs(SPListItem item, SPCachedItemEventProperties properties, SPAccessRequestsUtility.StatusToInt itemStatus, bool isStatusChanged, IEnumerable<SPRoleDefinition> roleDefs)
	{
		if (item == null)
		{
			return;
		}
		Guid result = Guid.Empty;
		Guid result2 = Guid.Empty;
		Guid result3 = Guid.Empty;
		try
		{
			string text = (string)item[SPAccessRequestsUtility.FieldIds.RequestedObjectUrl];
			if (string.IsNullOrEmpty(text) || !Guid.TryParse((string)item[SPAccessRequestsUtility.FieldIds.ListItemId], out result) || !Guid.TryParse((string)item[SPAccessRequestsUtility.FieldIds.ListId], out result2) || !Guid.TryParse((string)item[SPAccessRequestsUtility.FieldIds.RequestedWebID], out result3) || !(result != Guid.Empty) || !(result2 != Guid.Empty) || !(result3 != Guid.Empty))
			{
				return;
			}
			bool flag = (bool)item[SPAccessRequestsUtility.FieldIds.IsInvitation];
			string text2 = string.Empty;
			if (isStatusChanged)
			{
				switch (itemStatus)
				{
				case SPAccessRequestsUtility.StatusToInt.Revoked:
					text2 = "Revoked";
					break;
				case SPAccessRequestsUtility.StatusToInt.Accepted:
					text2 = "Accepted";
					break;
				case SPAccessRequestsUtility.StatusToInt.Approve:
					text2 = "Approved";
					break;
				case SPAccessRequestsUtility.StatusToInt.Denied:
					text2 = "Rejected";
					break;
				case SPAccessRequestsUtility.StatusToInt.Expired:
					text2 = "Expired";
					break;
				}
			}
			else
			{
				text2 = ((flag && itemStatus == SPAccessRequestsUtility.StatusToInt.Pending) ? "Updated" : string.Empty);
			}
			if (!string.IsNullOrEmpty(text2))
			{
				string arg = (flag ? "AccessInvitation" : "AccessRequest");
				string text3 = (flag ? ((string)item[SPAccessRequestsUtility.FieldIds.RequestedFor]) : ((string)item[SPAccessRequestsUtility.FieldIds.RequestedBy]));
				SPRoleDefinition sPRoleDefinition = SPAccessRequestsOperationHandler.GetSPRoleDefinition(properties, roleDefs);
				string documentName = string.Empty;
				string parentFolderName = string.Empty;
				GetDocumentNameAndParentFolder(text.Split(',')[0], (item.Web != null && item.Web.Site != null) ? item.Web.Site.Url : string.Empty, out documentName, out parentFolderName);
				if (!flag || itemStatus != SPAccessRequestsUtility.StatusToInt.Expired)
				{
					SPFile.WriteFileActivityLog(item.Web, result, WebUtility.UrlDecode(documentName), SPFileSystemObjectType.File, null, WebUtility.UrlDecode(parentFolderName), (item.Web != null) ? item.Web.WebTemplateId : 0, (item.Web != null && item.Web.CurrentUser != null) ? item.Web.CurrentUser.LoginName : null, string.IsNullOrEmpty(text3) ? string.Empty : text3, (sPRoleDefinition == null) ? string.Empty : sPRoleDefinition.Name, $"{arg}{text2}");
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6337554u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Exception while adding instrumentation logs for Access request/invitation events. The exception is {0}", ex.ToString());
		}
	}

	private static void GetDocumentNameAndParentFolder(string documentUrl, string siteUrl, out string documentName, out string parentFolderName)
	{
		documentName = string.Empty;
		parentFolderName = string.Empty;
		if (!string.IsNullOrEmpty(documentUrl))
		{
			string pattern = "&file=(?<fileName>[^&]*)";
			Regex regex = new Regex(pattern, RegexOptions.IgnoreCase);
			Match match = regex.Match(documentUrl);
			if (match.Success)
			{
				documentName = match.Result("${fileName}").Trim();
				return;
			}
			string[] array = documentUrl.Split('/');
			documentName = array[array.Length - 1];
			parentFolderName = documentUrl.Replace(siteUrl, string.Empty).Replace(documentName, string.Empty).Trim('/');
		}
	}
}
