using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Groups;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Sharing;

internal abstract class DocumentSharingPrincipal
{
	protected readonly Role m_role;

	protected readonly UserSharingResult m_userSharingResult;

	private bool m_sendEmailNotification;

	private bool m_principalOperationAlreadyFailed;

	public bool PrincipalOperationAlreadyFailed
	{
		get
		{
			return m_principalOperationAlreadyFailed;
		}
		set
		{
			m_principalOperationAlreadyFailed = value;
		}
	}

	public Role SharingRole => m_role;

	public abstract UserSharingResult SharingResult { get; }

	public bool ShouldSendEmailNotification => m_sendEmailNotification;

	public abstract string LoginName { get; }

	protected DocumentSharingPrincipal(Role role, UserSharingResult userSharingResult)
	{
		m_role = role;
		m_userSharingResult = userSharingResult;
		m_sendEmailNotification = false;
	}

	public void InitializeShouldSendEmailNotification(bool shouldSendEmailNotification)
	{
		m_sendEmailNotification = shouldSendEmailNotification;
	}

	internal abstract void SetupEmailNotification(List<SPUser> editUsers, List<SPUser> viewUsers, List<string> externalLoginsForView, List<string> externalLoginsForEdit);

	public void SetSharingResultFailure()
	{
		SharingResult.Status = false;
		PrincipalOperationAlreadyFailed = true;
	}

	public void SetSharingResultFailureAndMessage(string functionName, Exception Ex)
	{
		SetSharingResultFailure();
		ULS.SendTraceTag(7094432u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "{0}.{1}:{2}:{3}", "DocumentSharing", functionName, Ex.Message, Ex.ToString());
		SharingResult.Message = "DocumentSharing: " + SPResource.GetString("PermissionGrantingFailure", LoginName) + ": " + Ex.Message;
	}

	public static void ConstructLists(SPWeb web, List<UserRoleAssignment> userRoleAssignments, bool validateExistingPermissions, SPUserCollection resolvedUsers, bool guestSignInRequired, bool includeAnonymousLinksInNotification, out List<DocumentSharingKnownPrincipal> knownUsersList, out List<DocumentSharingUnknownPrincipal> unknownUsersList)
	{
		knownUsersList = new List<DocumentSharingKnownPrincipal>();
		unknownUsersList = new List<DocumentSharingUnknownPrincipal>();
		for (int i = 0; i < userRoleAssignments.Count; i++)
		{
			string userId = userRoleAssignments[i].UserId;
			Role role = userRoleAssignments[i].Role;
			UserSharingResult userSharingResult = new UserSharingResult();
			userSharingResult.User = userId;
			SPPrincipalInfo sPPrincipalInfo = null;
			SPUser byLoginNoThrow = resolvedUsers.GetByLoginNoThrow(userId);
			if (byLoginNoThrow != null)
			{
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.OM_2381299_GroupSiteEmailResolve) && SPUnifiedGroup.IsUnifiedGroup(byLoginNoThrow) && !SPDocumentSharingManager.IsValidEmail(byLoginNoThrow.Email))
				{
					ULS.SendTraceTag(8761354u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.High, "{0}:ConstructLists:Skipped resolving unified group via UserInfo in order to get the correct Email address:[LoginName={1}], [ID={2}], [Email={3}]", "DocumentSharing", byLoginNoThrow.LoginName, byLoginNoThrow.ID, byLoginNoThrow.Email);
				}
				else
				{
					ULS.SendTraceTag(7094434u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}:ConstructLists:Resolved user:[LoginName={1}], [ID={2}], [Email={3}]", "DocumentSharing", byLoginNoThrow.LoginName, byLoginNoThrow.ID, byLoginNoThrow.Email);
					sPPrincipalInfo = new SPPrincipalInfo(MatchType.AccountName, SPPrincipalType.User, byLoginNoThrow.LoginName, byLoginNoThrow.ID, byLoginNoThrow.Email, string.Empty, string.Empty, byLoginNoThrow.Name, string.Empty, string.Empty);
				}
			}
			if (sPPrincipalInfo == null)
			{
				try
				{
					if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SharingUseEnhancedSPResolve))
					{
						SPPrincipalType sPPrincipalType = SPPrincipalType.User | SPPrincipalType.SecurityGroup | SPPrincipalType.SharePointGroup;
						string[] entityTypes = null;
						if (web != null)
						{
							HashSet<string> hashSet = new HashSet<string>(SPClaimEntityTypes.ConvertFromPrincipalType(web, sPPrincipalType));
							hashSet.Remove(SPClaimEntityTypes.System);
							entityTypes = hashSet.ToArray();
						}
						sPPrincipalInfo = SPUtility.ResolvePrincipal(web, userId, sPPrincipalType, entityTypes, SPPrincipalSource.All, null, inputIsEmailOnly: false);
					}
					else
					{
						sPPrincipalInfo = SPUtility.ResolvePrincipal(web, userId, SPPrincipalType.User | SPPrincipalType.SecurityGroup | SPPrincipalType.SharePointGroup, SPPrincipalSource.All, null, inputIsEmailOnly: false);
						if (sPPrincipalInfo != null)
						{
							ULS.SendTraceTag(7094435u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}:ConstructLists:User is an known principal:[User={1},Type={2},Id={3},Email={4}]", "DocumentSharing", sPPrincipalInfo.LoginName, sPPrincipalInfo.PrincipalType, sPPrincipalInfo.PrincipalId, sPPrincipalInfo.Email);
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7094464u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.VerboseEx, "{0}.ConstructLists:{1}:{2}", "DocumentSharing", ex.Message, ex.ToString());
				}
			}
			if (sPPrincipalInfo == null)
			{
				userSharingResult.IsUserKnown = false;
				unknownUsersList.Add(new DocumentSharingUnknownPrincipal(role, userSharingResult, guestSignInRequired, includeAnonymousLinksInNotification));
				ULS.SendTraceTag(7094465u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}:ConstructLists:ResolvePrincipal failed. User is an unknown principal:[User={1}]", "DocumentSharing", userId);
			}
			else
			{
				userSharingResult.IsUserKnown = true;
				userSharingResult.DisplayName = sPPrincipalInfo.DisplayName;
				userSharingResult.Email = sPPrincipalInfo.Email;
				knownUsersList.Add(new DocumentSharingKnownPrincipal(sPPrincipalInfo, validateExistingPermissions, role, userSharingResult));
			}
		}
	}

	public static void AssignAllowedPermissions(SPSite site, bool isUserKnown, UserSharingResult result)
	{
		if (isUserKnown || site.ShareByEmailEnabled)
		{
			result.m_AllowedRoles.Add(Role.Edit);
			result.m_AllowedRoles.Add(Role.View);
			ULS.SendTraceTag(7094466u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}:AssignAllowedPermissions:Added Edit and View roles to the UserSharingResult object.", "DocumentSharing");
		}
		else
		{
			result.m_AllowedRoles.Add(Role.None);
			ULS.SendTraceTag(7094467u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}:AssignAllowedPermissions:Added no roles ('None') to the UserSharingResult object. IsUserKnown:{1}, SPSite.ShareByEmailEnabled:{2}.", "DocumentSharing", isUserKnown, site.ShareByEmailEnabled);
		}
	}
}
