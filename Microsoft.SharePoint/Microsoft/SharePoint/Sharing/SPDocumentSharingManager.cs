using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net.Mail;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Sharing;

[ClientCallableType(Name = "DocumentSharingManager", ServerTypeId = "10C23C0E-CEAD-4F15-9DEB-A0F1D7507495")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SPDocumentSharingManager
{
	private delegate void ResourceProcessingCallback(SPWeb inWeb, SPList inList, SPListItem inItem);

	internal const string DS_ComponentName = "DocumentSharing";

	private const string DOCUMENT_SHARING_ENABLED = "DocumentSharingEnabled";

	private static void SendEmailNotifications(SPWeb web, SPSecurableObject secObject, List<SPUser> resolvedUsers, List<string> externalEmailAddresses, string customMessage, string anonymousLink)
	{
		if (SPUtility.IsEmailServerSet(web))
		{
			CachedSenderInformation senderInfo = new CachedSenderInformation();
			SPSharingEmailHelper.SendResourceIsAvailableNotification(web, secObject, customMessage, resolvedUsers, externalEmailAddresses, anonymousLink, null, ccSender: true, senderInfo);
			return;
		}
		StringBuilder stringBuilder = new StringBuilder();
		if (resolvedUsers != null && resolvedUsers.Count > 0)
		{
			foreach (SPUser resolvedUser in resolvedUsers)
			{
				stringBuilder.Append(resolvedUser.Email + ", ");
			}
		}
		if (externalEmailAddresses != null && externalEmailAddresses.Count > 0)
		{
			foreach (string externalEmailAddress in externalEmailAddresses)
			{
				stringBuilder.Append(externalEmailAddress + ", ");
			}
		}
		ULS.SendTraceTag(7094409u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.VerboseEx, "{0}.SendEmailNotifications:{1}", "DocumentSharing", SPResource.GetString("EmailServerNotConfigured", web.Site.Url, stringBuilder.ToString().TrimEnd(' ', ',')));
	}

	internal static string EnsureAnonymousLink(SPSecurableObject secObject, bool bReadWrite)
	{
		if (!(secObject is SPListItem item))
		{
			return null;
		}
		string result = null;
		try
		{
			ISPShareableByLinkObject iSPShareableByLinkObject = SPShareByLinkHelper.GetISPShareableByLinkObject(item);
			if (iSPShareableByLinkObject != null)
			{
				result = iSPShareableByLinkObject.ShareByLink(bReadWrite);
			}
			else
			{
				ULS.SendTraceTag(7094410u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "{0}.EnsureAnonymousLink: Shareable Link object not found", "DocumentSharing");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7094411u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "{0}.EnsureAnonymousLink:{1}:{2}", "DocumentSharing", ex.Message, ex.ToString());
		}
		return result;
	}

	internal static bool IsValidEmail(string address)
	{
		if (string.IsNullOrEmpty(address))
		{
			return false;
		}
		MailAddress mailAddress = null;
		try
		{
			mailAddress = new MailAddress(address);
		}
		catch (FormatException)
		{
		}
		if (mailAddress != null)
		{
			return true;
		}
		return false;
	}

	public static SPRoleDefinition GetRoleDefinitionFromWeb(SPWeb web, Role role)
	{
		int roleDefinitionIdFromWeb = GetRoleDefinitionIdFromWeb(web, role);
		return web.RoleDefinitions.GetByIdNoThrow(roleDefinitionIdFromWeb);
	}

	[ClientCallableMethod(Name = "GetRoleDefinition")]
	internal static SPRoleDefinition GetRoleDefinition_Client(Role role)
	{
		return GetRoleDefinitionFromWeb(SPContext.Current.Web, role);
	}

	public static int GetRoleDefinitionIdFromWeb(SPWeb web, Role role)
	{
		SPStandardRoleInformation standardRoleDefinitions = SPStandardRoleInformation.GetStandardRoleDefinitions(web);
		int result = -1;
		SPRoleDefinition sPRoleDefinition = null;
		switch (role)
		{
		case Role.View:
			sPRoleDefinition = standardRoleDefinitions.Reader;
			break;
		case Role.Edit:
			sPRoleDefinition = standardRoleDefinitions.Editor;
			break;
		case Role.Owner:
			sPRoleDefinition = standardRoleDefinitions.Owner;
			break;
		}
		if (sPRoleDefinition != null)
		{
			result = sPRoleDefinition.Id;
		}
		return result;
	}

	private static List<UserRoleAssignment> CleanupRoleAssignments(List<UserRoleAssignment> initialRoleAssignments)
	{
		List<UserRoleAssignment> list = new List<UserRoleAssignment>();
		foreach (UserRoleAssignment initialRoleAssignment in initialRoleAssignments)
		{
			if (!string.IsNullOrWhiteSpace(initialRoleAssignment.UserId))
			{
				list.Add(initialRoleAssignment);
			}
		}
		return list;
	}

	private static bool CanUserManagePermissions(SPSecurableObject secObject)
	{
		bool result = true;
		try
		{
			secObject.CheckPermissions(SPBasePermissions.ManagePermissions);
			ULS.SendTraceTag(7094412u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.CanUserManagePermissions:Check succeeded.", "DocumentSharing");
		}
		catch (UnauthorizedAccessException ex)
		{
			result = false;
			ULS.SendTraceTag(7094413u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.VerboseEx, "{0}.CanUserManagePermissions:{1}:{2}", "DocumentSharing", ex.Message, ex.ToString());
		}
		catch (Exception ex2)
		{
			result = false;
			ULS.SendTraceTag(7094414u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.VerboseEx, "{0}.CanUserManagePermissions:{1}:{2}", "DocumentSharing", ex2.Message, ex2.ToString());
		}
		return result;
	}

	private static void GetAnonLinks(SPSecurableObject secObject, bool includeAnonymousLinksInNotification, List<SPUser> viewUsers, List<SPUser> editUsers, List<string> externalLoginsForView, List<string> externalLoginsForEdit, out string anonymousLinkForView, out string anonymousLinkForEdit)
	{
		anonymousLinkForView = null;
		anonymousLinkForEdit = null;
		if (includeAnonymousLinksInNotification)
		{
			if (viewUsers.Count > 0 || externalLoginsForView.Count > 0)
			{
				anonymousLinkForView = EnsureAnonymousLink(secObject, bReadWrite: false);
			}
			if (editUsers.Count > 0 || externalLoginsForEdit.Count > 0)
			{
				anonymousLinkForEdit = EnsureAnonymousLink(secObject, bReadWrite: true);
			}
		}
	}

	internal static bool ChangePermissions(SPWeb web, SPSecurableObject secObject, List<UserRoleAssignment> userRoleAssignments, bool validateExistingPermissions, SPUserCollection resolvedUsers, bool additivePermission, bool guestSignInRequired, List<UserSharingResult> updateResults, bool sendServerManagedNotification, string customMessage, bool includeAnonymousLinksInNotification)
	{
		return ChangePermissions(web, secObject, userRoleAssignments, validateExistingPermissions, resolvedUsers, additivePermission, guestSignInRequired, updateResults, sendServerManagedNotification, customMessage, includeAnonymousLinksInNotification, allowExternalSharing: true, propagateAcl: false);
	}

	internal static bool ChangePermissions(SPWeb web, SPSecurableObject secObject, List<UserRoleAssignment> userRoleAssignments, bool validateExistingPermissions, SPUserCollection resolvedUsers, bool additivePermission, bool guestSignInRequired, List<UserSharingResult> updateResults, bool sendServerManagedNotification, string customMessage, bool includeAnonymousLinksInNotification, bool propagateAcl)
	{
		return ChangePermissions(web, secObject, userRoleAssignments, validateExistingPermissions, resolvedUsers, additivePermission, guestSignInRequired, updateResults, sendServerManagedNotification, customMessage, includeAnonymousLinksInNotification, allowExternalSharing: true, propagateAcl);
	}

	internal static bool ChangePermissions(SPWeb web, SPSecurableObject secObject, List<UserRoleAssignment> userRoleAssignments, bool validateExistingPermissions, SPUserCollection resolvedUsers, bool additivePermission, bool guestSignInRequired, List<UserSharingResult> updateResults, bool sendServerManagedNotification, string customMessage, bool includeAnonymousLinksInNotification, bool allowExternalSharing, bool propagateAcl)
	{
		bool result = true;
		if (!CanUserManagePermissions(secObject))
		{
			ULS.SendTraceTag(7094415u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.VerboseEx, "{0}.ChangePermissions:{1}", "DocumentSharing", SPResource.GetString("NoManagePermission", "ChangePermissions()"));
			return false;
		}
		userRoleAssignments = CleanupRoleAssignments(userRoleAssignments);
		List<SPUser> list = new List<SPUser>();
		List<SPUser> list2 = new List<SPUser>();
		List<string> list3 = new List<string>();
		List<string> list4 = new List<string>();
		if (resolvedUsers == null)
		{
			List<string> list5 = new List<string>();
			for (int i = 0; i < userRoleAssignments.Count; i++)
			{
				list5.Add(userRoleAssignments[i].UserId);
			}
			resolvedUsers = web.AllUsers.GetCollectionCore(list5.ToArray(), SPUserCollectionFlags.UCF_FetchExtToken | SPUserCollectionFlags.UCF_FetchSTSToken | SPUserCollectionFlags.UCF_IgnoreNonNormalizedUser);
			ULS.SendTraceTag(7094416u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.ChangePermissions:Retrieved SPUserCollection for resolvedUsers since it was passed in as null", "DocumentSharing");
		}
		DocumentSharingPrincipal.ConstructLists(web, userRoleAssignments, validateExistingPermissions, resolvedUsers, guestSignInRequired, includeAnonymousLinksInNotification, out var knownUsersList, out var unknownUsersList);
		ULS.SendTraceTag(7094417u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.ChangePermissions:Granting bulk permissions to {1} known users.", "DocumentSharing", knownUsersList.Count);
		using (new SPMonitoredScope("SPDocumentSharingManager GrantPermissionBulk for Known users count: " + knownUsersList.Count))
		{
			SPSharingPermissionsHelper.GrantPermissionsBulk(web, secObject, knownUsersList, resolvedUsers, additivePermission, propagateAcl);
		}
		ULS.SendTraceTag(7094418u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.ChangePermissions:Adding bulk invitations to {1} unknown users.", "DocumentSharing", unknownUsersList.Count);
		using (new SPMonitoredScope("SPDocumentSharingManager GrantPermissionBulk for Unknown users count: " + unknownUsersList.Count))
		{
			DocumentSharingUnknownPrincipal.AddInvitationsBulk(web, secObject, unknownUsersList, allowExternalSharing, customMessage, sendServerManagedNotification);
		}
		List<DocumentSharingPrincipal> first = new List<DocumentSharingPrincipal>();
		foreach (DocumentSharingPrincipal item2 in first.Concat(knownUsersList).Concat(unknownUsersList))
		{
			if (item2.PrincipalOperationAlreadyFailed)
			{
				ULS.SendTraceTag(7094419u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.ChangePermissions:Operation failed for user result: [IsUserKnown={1}, Status={2}, Message={3}, User={4}, CurrentRole={5}]", "DocumentSharing", item2.SharingResult.IsUserKnown.ToString(), item2.SharingResult.Status.ToString(), item2.SharingResult.Message, item2.SharingResult.User, item2.SharingResult.CurrentRole.ToString());
				updateResults.Add(item2.SharingResult);
				continue;
			}
			try
			{
				DocumentSharingPrincipal.AssignAllowedPermissions(web.Site, item2.SharingResult.IsUserKnown, item2.SharingResult);
				if (sendServerManagedNotification && item2.ShouldSendEmailNotification)
				{
					item2.SetupEmailNotification(list, list2, list3, list4);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7094421u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.ChangePermissions:Exception encountered for user result: [IsUserKnown={1}, Status={2}, Message={3}, User={4}, CurrentRole={5}] , Exception:{6}", "DocumentSharing", item2.SharingResult.IsUserKnown, item2.SharingResult.Status, item2.SharingResult.Message, item2.SharingResult.User, item2.SharingResult.CurrentRole, ex);
				item2.SetSharingResultFailureAndMessage("ChangePermissions", ex);
			}
			updateResults.Add(item2.SharingResult);
		}
		GetAnonLinks(secObject, includeAnonymousLinksInNotification, list2, list, list3, list4, out var anonymousLinkForView, out var anonymousLinkForEdit);
		if (list.Count > 0 || list4.Count > 0)
		{
			SendEmailNotifications(web, secObject, list, list4, customMessage, anonymousLinkForEdit);
		}
		if (list2.Count > 0 || list3.Count > 0)
		{
			SendEmailNotifications(web, secObject, list2, list3, customMessage, anonymousLinkForView);
		}
		SPListItem item = secObject as SPListItem;
		if (SPFile.ShouldAddItemActivityLog(item))
		{
			string empty = string.Empty;
			foreach (UserRoleAssignment userRoleAssignment in userRoleAssignments)
			{
				empty = "Sharing" + ((userRoleAssignment.Role == Role.None) ? "Revoked" : "Set");
				SPFile.WriteItemSharingActivityLog(item, empty, userRoleAssignment.UserId, userRoleAssignment.Role.ToString());
			}
		}
		return result;
	}

	private static bool HasStandardRoles(SPWeb web)
	{
		SPStandardRoleInformation standardRoleDefinitions = SPStandardRoleInformation.GetStandardRoleDefinitions(web);
		return standardRoleDefinitions.HasStandardRoles;
	}

	internal static bool IsSharingSupported(SPList list)
	{
		if (IsDocumentSharingEnabled(list) || HasStandardRoles(list.ParentWeb))
		{
			return true;
		}
		return false;
	}

	[ClientCallable]
	public static bool IsDocumentSharingEnabled(SPList list)
	{
		bool result = false;
		if (list != null && list.RootFolder.Properties.ContainsKey("DocumentSharingEnabled"))
		{
			result = SPUtility.ParseBoolean(list.RootFolder.Properties["DocumentSharingEnabled"]);
		}
		return result;
	}

	[ClientCallable]
	public static bool CanMemberShare(SPList list)
	{
		return CanMemberShare(AclUIMode.DOCLIB, list, list.ParentWeb, additiveMode: true);
	}

	[ClientCallable]
	private static bool CanMemberShare(AclUIMode uiMode, SPSecurableObject securable, SPWeb web, bool additiveMode)
	{
		if (securable == null)
		{
			return false;
		}
		SPSharingHelper sPSharingHelper = new SPSharingHelper(uiMode, securable, null, web, additiveMode);
		return sPSharingHelper.MembersCanShareMode;
	}

	public static void SetDocumentSharingEnabled(SPList list, bool enabled)
	{
		if (IsDocumentSharingEnabled(list) != enabled)
		{
			list.RootFolder.Properties["DocumentSharingEnabled"] = enabled;
			list.RootFolder.Update();
		}
	}

	internal static bool VerifyResourceUrl(string resource)
	{
		if (resource == null || resource.Length == 0)
		{
			return false;
		}
		bool result = true;
		Uri uri = null;
		try
		{
			uri = new Uri(resource);
		}
		catch (Exception ex)
		{
			result = false;
			ULS.SendTraceTag(7094422u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "{0}.VerifyResourceUrl:{1}:{2}:{3}", "DocumentSharing", uri.ToString(), ex.Message, ex.ToString());
		}
		return result;
	}

	private static void ProcessResource(string resourceAddress, string monitoredScopeName, bool verifySharingEnabled, ResourceProcessingCallback callback)
	{
		if (!VerifyResourceUrl(resourceAddress))
		{
			throw new ArgumentException(SPResource.GetString("InvalidInputURL", resourceAddress));
		}
		using (new SPMonitoredScope("SPDocumentSharingManager." + monitoredScopeName))
		{
			Uri uri = new Uri(resourceAddress);
			try
			{
				using SPSite sPSite = new SPSite(uri.ToString());
				if (verifySharingEnabled && !sPSite.ShareByLinkEnabled)
				{
					throw new InvalidOperationException(SPResource.GetString("AnonymousAccessNotAvailableMessage"));
				}
				using SPWeb sPWeb = sPSite.OpenWeb();
				string absolutePath = uri.AbsolutePath;
				if ((sPWeb.GetFolder(absolutePath).Exists && sPWeb.GetFolder(absolutePath).DocumentLibrary != null) || sPWeb.GetFile(absolutePath).Exists)
				{
					SPListItem listItem = sPWeb.GetListItem(absolutePath);
					SPList inList = ((listItem != null) ? listItem.ParentList : sPWeb.GetList(absolutePath));
					callback(sPWeb, inList, listItem);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7094423u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "{0}.{1}:{2}:{3}", "DocumentSharing", monitoredScopeName, ex.Message, ex.ToString());
				throw;
			}
		}
	}

	public static string GetDocumentLink(string resourceAddress, bool bReadWrite)
	{
		string linkUrl = null;
		ProcessResource(resourceAddress, "GetDocumentLink", verifySharingEnabled: true, delegate(SPWeb inWeb, SPList inList, SPListItem inItem)
		{
			linkUrl = GetDocumentLink(inItem, bReadWrite);
		});
		return linkUrl;
	}

	internal static string GetDocumentLink(SPListItem inItem, bool bReadWrite)
	{
		string result = null;
		ISPShareableByLinkObject iSPShareableByLinkObject = SPShareByLinkHelper.GetISPShareableByLinkObject(inItem);
		if (iSPShareableByLinkObject != null)
		{
			result = iSPShareableByLinkObject.GetSharingLink(bReadWrite);
		}
		else
		{
			ULS.SendTraceTag(7094424u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "{0}.GetDocumentLink: Shareable Link object not found", "DocumentSharing");
		}
		return result;
	}

	internal static void GetDocumentLinks(SPListItem inItem, out string readLink, out string editLink)
	{
		ISPShareableByLinkObject iSPShareableByLinkObject = SPShareByLinkHelper.GetISPShareableByLinkObject(inItem);
		if (iSPShareableByLinkObject != null)
		{
			if (iSPShareableByLinkObject.CanGetSharingLink(isReadWrite: false))
			{
				readLink = iSPShareableByLinkObject.GetSharingLink(isReadWrite: false);
			}
			else
			{
				readLink = null;
			}
			if (iSPShareableByLinkObject.CanGetSharingLink(isReadWrite: true))
			{
				editLink = iSPShareableByLinkObject.GetSharingLink(isReadWrite: true);
			}
			else
			{
				editLink = null;
			}
		}
		else
		{
			readLink = null;
			editLink = null;
			ULS.SendTraceTag(7094425u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "{0}.GetDocumentLink: Shareable Link object not found", "DocumentSharing");
		}
	}

	public static string SetDocumentLink(string resourceAddress, bool bReadWrite, bool bClearLink)
	{
		string linkUrl = null;
		ProcessResource(resourceAddress, "SetDocumentLink", verifySharingEnabled: true, delegate(SPWeb inWeb, SPList inList, SPListItem inItem)
		{
			linkUrl = SetDocumentLink(inItem, bReadWrite, bClearLink);
		});
		return linkUrl;
	}

	internal static string SetDocumentLink(SPListItem inItem, bool bReadWrite, bool bClearLink)
	{
		string result = null;
		if (inItem != null)
		{
			ISPShareableByLinkObject iSPShareableByLinkObject = SPShareByLinkHelper.GetISPShareableByLinkObject(inItem);
			if (iSPShareableByLinkObject != null)
			{
				if (bClearLink)
				{
					iSPShareableByLinkObject.UnshareLink(bReadWrite);
				}
				else
				{
					result = iSPShareableByLinkObject.ShareByLink(bReadWrite);
				}
			}
			else
			{
				ULS.SendTraceTag(7094426u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "{0}.SetDocumentLink: Shareable Link object not found", "DocumentSharing");
			}
		}
		return result;
	}

	[ClientCallable]
	public static List<UserSharingResult> UpdateDocumentSharingInfo(string resourceAddress, List<UserRoleAssignment> userRoleAssignments, bool validateExistingPermissions, bool additiveMode, bool sendServerManagedNotification, string customMessage, bool includeAnonymousLinksInNotification, bool propagateAcl = false)
	{
		List<UserSharingResult> results = new List<UserSharingResult>();
		if (userRoleAssignments == null || userRoleAssignments.Count == 0)
		{
			throw new ArgumentException(SPResource.GetString("InvalidRoleAssignments"));
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.VerboseEx))
		{
			StringBuilder stringBuilder = new StringBuilder();
			if (userRoleAssignments != null && userRoleAssignments.Count > 0)
			{
				foreach (UserRoleAssignment userRoleAssignment in userRoleAssignments)
				{
					stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "<User={0},Role={1}>;", new object[2] { userRoleAssignment.UserId, userRoleAssignment.Role }));
				}
			}
			ULS.SendTraceTag(7094427u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.UpdateDocumentSharingInfo:resourceAddress={1},userRoleAssignments={2},validateExistingPermissions={3},additiveMode={4},sendServerManagedNotification={5},customMessage={6},includeAnonymousLinksInNotification={7}", "DocumentSharing", resourceAddress, stringBuilder.ToString(), validateExistingPermissions.ToString(), additiveMode.ToString(), sendServerManagedNotification.ToString(), customMessage, includeAnonymousLinksInNotification.ToString());
		}
		ProcessResource(resourceAddress, "UpdateDocumentSharingInfo", verifySharingEnabled: false, delegate(SPWeb inWeb, SPList inList, SPListItem inItem)
		{
			ULS.SendTraceTag(7094428u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.UpdateDocumentSharingInfo:inWeb={1},inList={2},inItem={3}", "DocumentSharing", (inWeb != null) ? inWeb.Url : "null", (inList != null) ? inList.ID.ToString() : "null", (inItem != null) ? inItem.ID.ToString() : "null");
			results = UpdateDocumentSharingInfo(inWeb, inList, inItem, userRoleAssignments, validateExistingPermissions, null, additiveMode, sendServerManagedNotification, customMessage, includeAnonymousLinksInNotification, propagateAcl);
		});
		return results;
	}

	internal static List<UserSharingResult> UpdateDocumentSharingInfo(SPWeb inWeb, SPList inList, SPListItem inItem, List<UserRoleAssignment> userRoleAssignments, bool validateExistingPermissions, SPUserCollection resolvedUsers, bool additiveMode, bool sendServerManagedNotification, string customMessage, bool includeAnonymousLinksInNotification)
	{
		return UpdateDocumentSharingInfo(inWeb, inList, inItem, userRoleAssignments, validateExistingPermissions, resolvedUsers, additiveMode, sendServerManagedNotification, customMessage, includeAnonymousLinksInNotification, propagateAcl: false);
	}

	internal static List<UserSharingResult> UpdateDocumentSharingInfo(SPWeb inWeb, SPList inList, SPListItem inItem, List<UserRoleAssignment> userRoleAssignments, bool validateExistingPermissions, SPUserCollection resolvedUsers, bool additiveMode, bool sendServerManagedNotification, string customMessage, bool includeAnonymousLinksInNotification, bool propagateAcl)
	{
		List<UserSharingResult> results = new List<UserSharingResult>();
		SPSecurableObject secObject = ((inItem != null) ? ((SPSecurableObject)inItem) : ((SPSecurableObject)inList));
		bool localMembersCanShare = CanMemberShare(AclUIMode.DOCUMENT, inItem, inWeb, additiveMode);
		if (!IsSharingSupported(inList) && !localMembersCanShare)
		{
			throw new InvalidOperationException(SPResource.GetString("SharingMethodNotSupported", "UpdateDocumentSharingInfo"));
		}
		if (localMembersCanShare)
		{
			foreach (UserRoleAssignment userRoleAssignment in userRoleAssignments)
			{
				if (userRoleAssignment.Role == Role.Owner)
				{
					throw new InvalidOperationException(SPResource.GetString("SharingMethodNotSupported", "UpdateDocumentSharingInfo"));
				}
			}
		}
		SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(localMembersCanShare, delegate
		{
			if (localMembersCanShare)
			{
				foreach (UserRoleAssignment userRoleAssignment2 in userRoleAssignments)
				{
					SPAudit.WriteAuditEvent(inWeb, inWeb.Url, SPAuditItemType.Document, SPAuditEventType.SecGroupMemberAdd, "DocumentSharingManager.cs", "SPDocumentSharingManager.UpdateDocumentSharingInfo", string.Format(CultureInfo.InvariantCulture, "<Sharer>{0}</Sharer><Sharees>{1}</Sharees><Role>{2}</Role>", new object[3]
					{
						inWeb.CurrentUser.ID,
						userRoleAssignment2.UserId,
						userRoleAssignment2.Role
					}));
				}
			}
			if (!ChangePermissions(inWeb, secObject, userRoleAssignments, validateExistingPermissions, resolvedUsers, additiveMode, guestSignInRequired: true, results, sendServerManagedNotification, customMessage, includeAnonymousLinksInNotification, propagateAcl))
			{
				throw new UnauthorizedAccessException(SPResource.GetString("NoPermissionMessage"));
			}
		});
		return results;
	}
}
