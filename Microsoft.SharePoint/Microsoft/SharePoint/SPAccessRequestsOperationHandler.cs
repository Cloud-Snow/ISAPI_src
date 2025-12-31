using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal static class SPAccessRequestsOperationHandler
{
	public static void ItemAddedHandler(SPCachedItemEventProperties properties)
	{
		try
		{
			SPListItem listItem = properties.ListItem;
			if ((bool)listItem[SPAccessRequestsUtility.FieldIds.IsInvitation])
			{
				HandleNewInvitation(properties);
			}
			else
			{
				HandleNewAccessRequests(properties);
			}
			CleanUpList(properties);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(374341u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, ex.Message);
		}
	}

	public static bool ItemUpdating(SPCachedItemEventProperties properties, SPUserCollection users, SPGroupCollection groups, IEnumerable<SPRoleDefinition> roleDefs)
	{
		bool result = false;
		try
		{
			SPListItem listItem = properties.ListItem;
			bool flag = (bool)listItem[SPAccessRequestsUtility.FieldIds.IsInvitation];
			int newStatus = -1;
			if (flag)
			{
				result = ((!IsStatusChanging(properties, out newStatus)) ? HandleExistingInvitation(properties) : HandleInvitationStatusChanging(properties, users, groups, roleDefs));
			}
			else if (IsStatusChanging(properties, out newStatus))
			{
				result = HandleRequestStatusChanging(properties, users, groups, roleDefs);
			}
			else if (ConversationAdding(properties))
			{
				if (!HandleConversationAdding(properties, users))
				{
					ULS.SendTraceTag(3978758u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Failed to send conversation update to user. Please investigate.");
				}
				result = true;
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(374342u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "AccessRequestsList.ItemUpdating() exception {0}", ex.Message);
			result = false;
		}
		return result;
	}

	internal static RequestedObjectInfo FindUniquelyPermissionedObjectRequested(SPListItem request, SPWeb eventItemWeb)
	{
		SPSite site = eventItemWeb.Site;
		Guid result = Guid.Empty;
		if (Guid.TryParse((string)request[SPAccessRequestsUtility.FieldIds.RequestedWebID], out result) && result != Guid.Empty)
		{
			SPWeb sPWeb = eventItemWeb;
			if (eventItemWeb.ID != result)
			{
				sPWeb = site.OpenWeb(result);
			}
			SPList sPList = null;
			SPListItem sPListItem = null;
			Guid result2 = Guid.Empty;
			if (Guid.TryParse((string)request[SPAccessRequestsUtility.FieldIds.ListId], out result2) && result2 != Guid.Empty)
			{
				sPList = sPWeb.Lists.GetById(result2);
				Guid result3 = Guid.Empty;
				if (Guid.TryParse((string)request[SPAccessRequestsUtility.FieldIds.ListItemId], out result3) && result3 != Guid.Empty)
				{
					sPListItem = sPList.GetItemByUniqueId(result3);
				}
			}
			if (sPListItem != null && sPListItem.ParentList.BaseType == SPBaseType.DocumentLibrary && !sPListItem.Url.Equals(sPWeb.RootFolder.WelcomePage, StringComparison.OrdinalIgnoreCase))
			{
				SPSharingPermissionsHelper.EnsureUniquePermissions(sPListItem);
				return new RequestedObjectInfo(sPListItem, sPList, sPListItem, sPListItem.Web.Site);
			}
			if (sPList != null)
			{
				if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DocLibExternalSharing))
				{
					SPSharingPermissionsHelper.EnsureUniquePermissions(sPList);
					ULS.SendTraceTag(8697030u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "The list or DocLib : '{0}' now has unique permissions", sPList.RootFolderUrl);
					return new RequestedObjectInfo(sPList, sPList, null, sPList.ParentWeb.Site);
				}
				if (sPList.HasUniqueRoleAssignments)
				{
					return new RequestedObjectInfo(sPList, sPList, null, sPList.ParentWeb.Site);
				}
			}
			if (sPWeb != null && sPWeb.HasUniqueRoleAssignments)
			{
				return new RequestedObjectInfo(sPWeb, null, null, sPWeb.Site);
			}
		}
		return new RequestedObjectInfo(null, null, null, null);
	}

	private static void HandleNewInvitation(SPCachedItemEventProperties properties)
	{
		HandleInvitationCore(properties, isMessageUpdate: false);
	}

	private static bool HandleExistingInvitation(SPCachedItemEventProperties properties)
	{
		bool result = false;
		if (TryGetIntFromAfterField(properties, SPAccessRequestsUtility.FieldIds.Status, out var value))
		{
			if (value == 0)
			{
				HandleInvitationCore(properties, isMessageUpdate: true);
				ExtendInvitationIfNeeded(properties);
			}
			result = true;
		}
		return result;
	}

	private static void ExtendInvitationIfNeeded(SPCachedItemEventProperties properties)
	{
		int newStatus = -1;
		DateTime expiryTime = (DateTime)properties.ListItem[SPAccessRequestsUtility.FieldIds.Expires];
		if (!IsStatusChanging(properties, out newStatus))
		{
			newStatus = (int)properties.ListItem[SPAccessRequestsUtility.FieldIds.Status];
		}
		if (SPAccessRequestsUtility.ShouldExtendInvitationCore(newStatus, expiryTime))
		{
			DateTime expiryDateForInvitations = SPAccessRequestsUtility.GetExpiryDateForInvitations();
			properties.AfterProperties[SPAccessRequestsUtility.FieldIds.Expires] = SPUtility.CreateISO8601DateTimeFromSystemDateTime(expiryDateForInvitations);
		}
	}

	private static void HandleInvitationCore(SPCachedItemEventProperties properties, bool isMessageUpdate)
	{
		if ((SPSharingEmailHelper.ReturnInvitationLinkFeatureEnabled() && (properties == null || !properties.SendInvitationEmail)) || SPSharingEmailHelper.SendInvitation(properties, isMessageUpdate))
		{
			return;
		}
		ULS.SendTraceTag(374340u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Invitation email not sent.");
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenBccExternalSharingInvitations))
		{
			string text = null;
			if (properties.ListItem != null)
			{
				SPListItem listItem = properties.ListItem;
				text = (string)listItem[SPAccessRequestsUtility.FieldIds.RequestedFor];
			}
			else
			{
				ULS.SendTraceTag(8743139u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Could not get invitee email.");
			}
			string message = string.Format(CultureInfo.CurrentUICulture, SPResource.GetString(CultureInfo.CurrentUICulture, "AccessRequestList_FailedToSendEmail"), new object[2]
			{
				text,
				ULS.CorrelationGetVisibleID()
			});
			throw new InvalidOperationException(message);
		}
	}

	private static void HandleNewAccessRequests(SPCachedItemEventProperties properties)
	{
		SPListItem listItem = properties.ListItem;
		string conversationFromItem = SPAccessRequestsUtility.GetConversationFromItem(listItem);
		string objRequestedTitle = (string)listItem[SPAccessRequestsUtility.FieldIds.RequestedObjectTitle];
		if (!SPSharingEmailHelper.SendSiteOwnerNotification(properties, objRequestedTitle, properties.RequestedBy, properties.RequestedFor, conversationFromItem))
		{
			ULS.SendTraceTag(1337431u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Site owner notification not sent");
		}
	}

	private static bool HandleConversationAdding(SPCachedItemEventProperties properties, SPUserCollection users)
	{
		SPWeb web = properties.Web;
		SPListItem listItem = properties.ListItem;
		string conversationFromItem = GetConversationFromItem(properties);
		int id = (int)properties.ListItem[SPAccessRequestsUtility.FieldIds.RequestedForUserId];
		int id2 = (int)properties.ListItem[SPAccessRequestsUtility.FieldIds.RequestedByUserId];
		bool flag = web.CurrentUser.ID == 1073741823;
		string objRequestedTitle = (string)listItem[SPAccessRequestsUtility.FieldIds.RequestedObjectTitle];
		if (flag)
		{
			return SPSharingEmailHelper.SendSiteOwnerNotification(properties, objRequestedTitle, users.GetByID(id2), users.GetByID(id), conversationFromItem);
		}
		return SPSharingEmailHelper.SendRequestorNotification(properties, objRequestedTitle, users.GetByID(id2), users.GetByID(id), conversationFromItem, isMessageUpdate: true, -1);
	}

	private static bool ConversationAdding(SPCachedItemEventProperties properties)
	{
		try
		{
			string value = (string)properties.AfterProperties[SPAccessRequestsUtility.FieldIds.Conversation];
			if (!string.IsNullOrWhiteSpace(value))
			{
				return true;
			}
		}
		catch (ArgumentNullException ex)
		{
			ULS.SendTraceTag(374347u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Exception occured while accessing the conversation from an item in access request list. {0}", ex.Message);
		}
		return false;
	}

	internal static bool IsStatusChanging(SPCachedItemEventProperties properties, out int newStatus)
	{
		bool result = false;
		newStatus = -1;
		SPListItem listItem = properties.ListItem;
		if (listItem != null)
		{
			try
			{
				int num = (int)listItem[SPAccessRequestsUtility.FieldIds.Status];
				if (TryGetIntFromAfterField(properties, SPAccessRequestsUtility.FieldIds.Status, out newStatus) && num != newStatus)
				{
					result = true;
				}
			}
			catch (ArgumentNullException ex)
			{
				ULS.SendTraceTag(1372570u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Exception occured while accessing the status from an item in access request list. {0}", ex.Message);
			}
		}
		return result;
	}

	private static bool HandleRequestStatusChanging(SPCachedItemEventProperties properties, SPUserCollection users, SPGroupCollection groups, IEnumerable<SPRoleDefinition> roleDefs)
	{
		bool result = false;
		int reqForUserId = (int)properties.ListItem[SPAccessRequestsUtility.FieldIds.RequestedForUserId];
		int num = (int)properties.ListItem[SPAccessRequestsUtility.FieldIds.RequestedByUserId];
		if (TryGetIntFromAfterField(properties, SPAccessRequestsUtility.FieldIds.Status, out var value))
		{
			result = true;
			SPListItem listItem = properties.ListItem;
			string text = string.Empty;
			switch ((SPAccessRequestsUtility.StatusToInt)value)
			{
			case SPAccessRequestsUtility.StatusToInt.Pending:
				text = SPAccessRequestsUtility.StatusToInt.Pending.ToString();
				HandleConversationAdding(properties, users);
				break;
			case SPAccessRequestsUtility.StatusToInt.Approve:
				text = SPAccessRequestsUtility.StatusToInt.Approve.ToString();
				result = HandleStatusChangingToApprove(properties, num, reqForUserId, value, users, groups, roleDefs);
				break;
			case SPAccessRequestsUtility.StatusToInt.Expired:
				text = SPAccessRequestsUtility.StatusToInt.Expired.ToString();
				break;
			case SPAccessRequestsUtility.StatusToInt.Accepted:
				text = SPAccessRequestsUtility.StatusToInt.Accepted.ToString();
				break;
			case SPAccessRequestsUtility.StatusToInt.Denied:
			{
				ULS.SendTraceTag(3549331u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPAccessRequestsOperationHandler::HandleRequestStatusChanging - Deny Access Request start.");
				string conversationFromItem = GetConversationFromItem(properties);
				string objRequestedTitle = (string)listItem[SPAccessRequestsUtility.FieldIds.RequestedObjectTitle];
				SPSharingEmailHelper.SendRequestorNotification(properties, objRequestedTitle, users.GetByID(num), users.GetByID(num), conversationFromItem, isMessageUpdate: false, value);
				text = SPAccessRequestsUtility.StatusToInt.Denied.ToString();
				ULS.SendTraceTag(3549332u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPAccessRequestsOperationHandler::HandleRequestStatusChanging - Deny Access Request success.");
				break;
			}
			case SPAccessRequestsUtility.StatusToInt.Revoked:
				text = SPAccessRequestsUtility.StatusToInt.Revoked.ToString();
				break;
			}
			ULS.SendTraceTag(374349u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Changed item status to {0}", text);
		}
		return result;
	}

	private static bool HandleStatusChangingToApprove(SPCachedItemEventProperties properties, int reqByUserId, int reqForUserId, int newStatus, SPUserCollection users, SPGroupCollection groups, IEnumerable<SPRoleDefinition> roleDefs)
	{
		bool result = false;
		SPWeb web = properties.Web;
		SPListItem listItem = properties.ListItem;
		SPSecurableObject sPSecurableObject = null;
		sPSecurableObject = FindUniquelyPermissionedObjectRequested(properties.Web, listItem);
		if (CanGrantOnObjectRequested(sPSecurableObject))
		{
			bool flag = true;
			int num = (int)listItem[SPAccessRequestsUtility.FieldIds.Status];
			if (num == 1)
			{
				flag = false;
			}
			if (flag)
			{
				ULS.SendTraceTag(3549333u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPAccessRequestsOperationHandler::HandleStatusChangingToApprove - Approve Access Request start.");
				if (AddUser(sPSecurableObject, properties, reqForUserId, users, groups, roleDefs))
				{
					result = true;
					AddApprovedByToItem(properties);
					SPUser byID = users.GetByID(reqByUserId);
					SPUser byID2 = users.GetByID(reqForUserId);
					string conversationFromItem = GetConversationFromItem(properties);
					string objRequestedTitle = (string)listItem[SPAccessRequestsUtility.FieldIds.RequestedObjectTitle];
					SPSharingEmailHelper.SendRequestorNotification(properties, objRequestedTitle, byID, byID2, conversationFromItem, isMessageUpdate: false, newStatus);
					if (reqByUserId != reqForUserId && (bool)listItem[SPAccessRequestsUtility.FieldIds.SendWelcomeEmail])
					{
						string value = (string)listItem[SPAccessRequestsUtility.FieldIds.WelcomeEmailSubject];
						string messageBody = SPSharingEmailHelper.GetMessageBody(listItem);
						if (!string.IsNullOrWhiteSpace(value) && ((SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AccessRequestEmailImprovements)) || !string.IsNullOrWhiteSpace(messageBody)))
						{
							List<SPUser> list = new List<SPUser>();
							list.Add(byID2);
							SPSharingEmailHelper.SendResourceIsAvailableNotification(web, sPSecurableObject, messageBody, list, null, null, byID, ccSender: false);
						}
					}
					ULS.SendTraceTag(3549334u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPAccessRequestsOperationHandler::HandleStatusChangingToApprove - Approve Access Request success.");
				}
			}
		}
		return result;
	}

	private static SPSecurableObject FindUniquelyPermissionedObjectRequested(SPWeb web, SPListItem request)
	{
		return FindUniquelyPermissionedObjectRequested(request, web).SecurableObject;
	}

	private static bool CanGrantOnObjectRequested(SPSecurableObject objectRequested)
	{
		if (objectRequested != null && objectRequested.HasUniqueRoleAssignments)
		{
			return objectRequested.DoesUserHavePermissions(SPBasePermissions.ManagePermissions);
		}
		return false;
	}

	private static bool HandleInvitationStatusChanging(SPCachedItemEventProperties properties, SPUserCollection users, SPGroupCollection groups, IEnumerable<SPRoleDefinition> roleDefs)
	{
		bool result = false;
		if (TryGetIntFromAfterField(properties, SPAccessRequestsUtility.FieldIds.Status, out var value))
		{
			string text = string.Empty;
			switch ((SPAccessRequestsUtility.StatusToInt)value)
			{
			case SPAccessRequestsUtility.StatusToInt.Accepted:
			{
				if (TryGetIntFromAfterField(properties, SPAccessRequestsUtility.FieldIds.RequestedForUserId, out var value2))
				{
					HandleStatusChangingToAccepted(properties, value2, users, groups, roleDefs);
					text = SPAccessRequestsUtility.StatusToInt.Accepted.ToString();
					result = true;
				}
				break;
			}
			case SPAccessRequestsUtility.StatusToInt.Pending:
			case SPAccessRequestsUtility.StatusToInt.Expired:
			case SPAccessRequestsUtility.StatusToInt.Revoked:
				result = true;
				break;
			default:
				ULS.SendTraceTag(2427100u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "HandleStatusChanging: status {0} was unexpected for an invitation", (SPAccessRequestsUtility.StatusToInt)value);
				break;
			}
			if (!string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(1372571u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "HandleStatusChanging: item status to {0}", text);
			}
		}
		return result;
	}

	private static void HandleStatusChangingToAccepted(SPCachedItemEventProperties properties, int reqForUserId, SPUserCollection users, SPGroupCollection groups, IEnumerable<SPRoleDefinition> roleDefs)
	{
		SPListItem listItem = properties.ListItem;
		SPWeb web = properties.Web;
		SPSecurableObject objectRequested = FindUniquelyPermissionedObjectRequested(web, listItem);
		if (!web.Site.ShareByEmailEnabled)
		{
			ULS.SendTraceTag(1372572u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Accepted handler will not give access to the invitee because share-by-email is not enabled on the requested object's site collection");
			return;
		}
		if (!CanGrantOnObjectRequested(objectRequested))
		{
			ULS.SendTraceTag(1372573u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Accepted handler will not give access to the invitee because the current user doesn't have grant permissions on the requested object");
			return;
		}
		bool flag = true;
		int num = (int)listItem[SPAccessRequestsUtility.FieldIds.Status];
		if (num == 2)
		{
			flag = false;
		}
		if (flag)
		{
			AddUser(objectRequested, properties, reqForUserId, users, groups, roleDefs);
		}
	}

	private static bool TryGetIntFromAfterField(SPCachedItemEventProperties properties, Guid fieldId, out int value)
	{
		value = -1;
		string s = null;
		try
		{
			s = properties.AfterProperties[fieldId] as string;
		}
		catch
		{
		}
		return int.TryParse(s, out value);
	}

	internal static string GetConversationFromItem(SPCachedItemEventProperties properties)
	{
		TryGetStringFromAfterField(properties, SPAccessRequestsUtility.FieldIds.Conversation, out var value);
		return value;
	}

	internal static SPRoleDefinition GetSPRoleDefinition(SPCachedItemEventProperties properties, IEnumerable<SPRoleDefinition> roleDefs)
	{
		if (!TryGetPermissionLevel(properties, out var permissionLevel))
		{
			return null;
		}
		return GetRoleDefFromEnumerable(roleDefs, permissionLevel);
	}

	private static bool TryGetStringFromAfterField(SPCachedItemEventProperties properties, Guid fieldId, out string value)
	{
		value = null;
		try
		{
			value = properties.AfterProperties[fieldId] as string;
		}
		catch
		{
		}
		return !string.IsNullOrEmpty(value);
	}

	private static void AddApprovedByToItem(SPCachedItemEventProperties properties)
	{
		SPUser currentUser = properties.Web.CurrentUser;
		SPFieldUserValue value = new SPFieldUserValue(properties.Web, currentUser.ID, currentUser.LoginName);
		properties.ListItem[SPAccessRequestsUtility.FieldIds.ApprovedBy] = value;
	}

	private static bool AddUser(SPSecurableObject objectRequested, SPCachedItemEventProperties properties, int reqForUserId, SPUserCollection users, SPGroupCollection groups, IEnumerable<SPRoleDefinition> roleDefs)
	{
		bool flag = false;
		try
		{
			string permissionType;
			bool flag2 = TryGetPermissionType(properties, out permissionType);
			if (TryGetPermissionLevel(properties, out var permissionLevel) && flag2)
			{
				flag = ((!permissionType.Equals(SPAccessRequestsUtility.Strings.roleDefinition)) ? AddUserToSharePointGroup(objectRequested, permissionLevel, reqForUserId, users, groups) : AddUserGivenRoleDefinition(objectRequested, permissionLevel, reqForUserId, users, roleDefs));
			}
			else
			{
				ULS.SendTraceTag(1856290u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "No permission level or type set on the access request. Can't add user.");
				flag = false;
			}
		}
		catch (SPException ex)
		{
			flag = false;
			ULS.SendTraceTag(374350u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Exception occured while adding a user to the site. {0}", ex.Message);
		}
		return flag;
	}

	private static bool TryGetPermissionType(SPCachedItemEventProperties properties, out string permissionType)
	{
		bool flag = false;
		flag = TryGetStringFromAfterField(properties, SPAccessRequestsUtility.FieldIds.PermissionType, out permissionType);
		if (!flag)
		{
			permissionType = (string)properties.ListItem[SPAccessRequestsUtility.FieldIds.PermissionType];
			flag = true;
		}
		return flag;
	}

	private static bool TryGetPermissionLevel(SPCachedItemEventProperties properties, out int permissionLevel)
	{
		bool flag = TryGetIntFromAfterField(properties, SPAccessRequestsUtility.FieldIds.PermissionLevelRequested, out permissionLevel);
		if (!flag)
		{
			flag = SPAccessRequestsUtility.TryParseValueAsInt(properties.ListItem[SPAccessRequestsUtility.FieldIds.PermissionLevelRequested], out permissionLevel);
		}
		return flag;
	}

	private static bool AddUserToSharePointGroup(SPSecurableObject objectRequested, int permissionLevel, int reqForUserId, SPUserCollection users, SPGroupCollection groups)
	{
		if (objectRequested.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
		{
			SPUser byID = users.GetByID(reqForUserId);
			if (users != null && groups != null)
			{
				SPGroup byIDNoThrow = groups.GetByIDNoThrow(permissionLevel);
				if (byIDNoThrow != null)
				{
					try
					{
						byIDNoThrow.Users.AddUser(byID);
					}
					catch (UnauthorizedAccessException ex)
					{
						if (!byIDNoThrow.CanCurrentUserEditMembership)
						{
							ULS.SendTraceTag(6333189u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "UnauthorizedAccessException occured while adding a user to the SPGroup [id={0}]. User {1} does not have the right permissions for this operation. {2}", permissionLevel, byID.LoginName, ex);
						}
						throw;
					}
					return true;
				}
			}
		}
		return false;
	}

	private static bool AddUserGivenRoleDefinition(SPSecurableObject objectRequested, int permissionLevel, int reqForUserId, SPUserCollection users, IEnumerable<SPRoleDefinition> roleDefs)
	{
		if (objectRequested.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
		{
			try
			{
				SPRoleDefinition roleDefFromEnumerable = GetRoleDefFromEnumerable(roleDefs, permissionLevel);
				if (roleDefFromEnumerable != null)
				{
					SPUser byID = users.GetByID(reqForUserId);
					if (byID != null)
					{
						SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(byID);
						sPRoleAssignment.RoleDefinitionBindings.Add(roleDefFromEnumerable);
						SPSharingPermissionsHelper.EnsureUniquePermissions(objectRequested);
						objectRequested.RoleAssignments.Add(sPRoleAssignment);
						return true;
					}
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(374351u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Exception occured while adding a user to the site user role defintions. {0}", ex.Message);
			}
		}
		return false;
	}

	private static SPRoleDefinition GetRoleDefFromEnumerable(IEnumerable<SPRoleDefinition> roleDefs, int permissionLevel)
	{
		foreach (SPRoleDefinition roleDef in roleDefs)
		{
			if (roleDef.Id == permissionLevel)
			{
				return roleDef;
			}
		}
		return null;
	}

	private static void CleanUpList(SPCachedItemEventProperties properties)
	{
		SPSite site = properties.Site;
		SPList list = properties.List;
		uint maxItemsPerThrottledOperation = site.WebApplication.MaxItemsPerThrottledOperation;
		if (list.ItemCount > (int)(0.9 * (double)maxItemsPerThrottledOperation))
		{
			ParameterizedThreadStart start = CleanUpListIfNeeded;
			Thread thread = new Thread(start);
			thread.IsBackground = true;
			thread.Start(SPAccessRequestsUtility.GetUrlToPendingRequestsPage(properties.Web, SPAccessRequestsUtility.RequestsPageType.PendingRequestsAndInvitations));
		}
	}

	private static void CleanUpListIfNeeded(object objInfo)
	{
		using (new SPTaskUsageMonitoredScope(null, "SPAccessRequests List Clean Up Scope"))
		{
			string text = (string)objInfo;
			using SPSite sPSite = new SPSite(text);
			using SPWeb sPWeb = sPSite.OpenWeb();
			SPList list = sPWeb.GetList(sPWeb.GetServerRelativeUrlFromUrl(text));
			uint maxItemsPerThrottledOperation = sPSite.WebApplication.MaxItemsPerThrottledOperation;
			uint num = 0u;
			try
			{
				Convert.ToUInt32((double)list.ItemCount - 0.7 * (double)maxItemsPerThrottledOperation);
			}
			catch (OverflowException ex)
			{
				ULS.SendTraceTag(2361093u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPAccessRequests.cs::CleanUpListIfNeeded Overflow exception when trying to find items to delete from access requests list. Message was: " + ex.Message);
			}
			if (num == 0)
			{
				return;
			}
			ULS.SendTraceTag(374344u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPAccessRequests.cs::CleanUpListIfNeeded Access Request List clean up started. Trying to delete {0} old items (atmost {1} items at a time.)", num, maxItemsPerThrottledOperation);
			while (num != 0)
			{
				SPQuery sPQuery = new SPQuery();
				uint num2 = (sPQuery.RowLimit = Math.Min(maxItemsPerThrottledOperation, num));
				num -= num2;
				sPQuery.ViewFields = "<FieldRef Name='ID' />";
				sPQuery.ViewFieldsOnly = true;
				sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "<OrderBy><FieldRef Name='{0}' Ascending='TRUE' /></OrderBy>", new object[1] { list.Fields[SPBuiltInFieldId.Modified].InternalName });
				SPListItemCollection sPListItemCollection = null;
				int num4 = 0;
				try
				{
					sPListItemCollection = list.GetItems(sPQuery);
					int count = sPListItemCollection.Count;
					int[] array = new int[count];
					for (int i = 0; i < count; i++)
					{
						SPListItem sPListItem = sPListItemCollection[i];
						array[i] = sPListItem.ID;
					}
					for (int j = 0; j < count; j++)
					{
						SPListItem itemByIdSelectedFields = list.GetItemByIdSelectedFields(array[j]);
						itemByIdSelectedFields.Delete();
						num4++;
					}
					list.Update();
				}
				catch (SPException ex2)
				{
					ULS.SendTraceTag(374345u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPAccessRequests.cs::CleanUpListIfNeeded Exception while cleaning up Access Request list. {0}", ex2.Message);
				}
				ULS.SendTraceTag(374346u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPAccessRequests.cs::CleanUpListIfNeeded Access Request List cleaned up. Deleted {0} old items.", num4);
			}
			ULS.SendTraceTag(2361094u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPAccessRequests.cs::CleanUpListIfNeeded Access Request List clean up finished.)", num, maxItemsPerThrottledOperation);
		}
	}
}
