using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class SPShareByLinkImplementation
{
	private static void ThrowAppropriateException(SPWeb web, ShareByLinkFailureReason failureReason)
	{
		string text = null;
		if (failureReason == ShareByLinkFailureReason.ForceCheckoutEditLink)
		{
			ULS.SendTraceTag(5841933u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkImplementation.ShareByLink : Editable share by link attempted in a ForceCheckout list.");
			text = SPResource.GetString(web.LanguageCulture, "ShareByLink_ForceCheckoutEdit");
		}
		else
		{
			ULS.SendTraceTag(5841934u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.VerboseEx, "SPShareByLinkImplementation.ShareByLink : Share by link failed.");
			text = "";
		}
		if (!string.IsNullOrWhiteSpace(text))
		{
			throw new InvalidOperationException(text);
		}
		throw new InvalidOperationException();
	}

	internal static string GetPreAuthorizedAccessUrl(ISPShareableByLinkObject shareableObject, TimeSpan timeToLive)
	{
		return GetPreAuthorizedAccessUrl(shareableObject.Web, shareableObject.Item, shareableObject.IsContainer, shareableObject.UniqueId, timeToLive);
	}

	internal static string GetPreAuthorizedAccessUrl(SPWeb web, SPListItem item, bool isContainer, Guid uniqueId, TimeSpan timeToLive)
	{
		if (web == null)
		{
			throw SPUtility.GetStandardArgumentNullException("web");
		}
		if (item == null)
		{
			throw SPUtility.GetStandardArgumentNullException("item");
		}
		if (!item.DoesUserHavePermissions(SPBasePermissions.ViewListItems))
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
		if (timeToLive > web.Site.WebApplication.MaxPreAuthorizedAccessUrlTimeToLive)
		{
			timeToLive = web.Site.WebApplication.MaxPreAuthorizedAccessUrlTimeToLive;
		}
		SPUser currentUser = web.CurrentUser;
		DateTime value = DateTime.Parse(DateTime.UtcNow.Add(timeToLive).ToString());
		value = DateTime.SpecifyKind(value, DateTimeKind.Utc);
		return SPShareByLinkHelper.FormPreAuthUrl(web, isReadWrite: false, isContainer, uniqueId, currentUser.ID, value, SPShareByLinkHelper.SharingType.Default);
	}

	internal static string ShareByLink(ISPShareableByLinkObject shareableObject, bool isReadWrite, SPShareByLinkHelper.SharingType type)
	{
		return ShareByLink(shareableObject, isReadWrite, type, null);
	}

	internal static string ShareByLink(ISPShareableByLinkObject shareableObject, bool isReadWrite, SPShareByLinkHelper.SharingType type, DateTime? expiration)
	{
		ShareByLinkFailureReason failureReason = ShareByLinkFailureReason.None;
		if (type < SPShareByLinkHelper.SharingType.Default || type >= SPShareByLinkHelper.SharingType.Max)
		{
			throw new NotSupportedException();
		}
		if (!IsShareableByLink(shareableObject, isReadWrite, type, out failureReason))
		{
			ThrowAppropriateException(shareableObject.Web, failureReason);
		}
		if (!shareableObject.Item.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
		int userId = 0;
		if ((type == SPShareByLinkHelper.SharingType.Default || type == SPShareByLinkHelper.SharingType.Organization) && SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
		{
			bool bOperationFailed = false;
			SPSharingLinksList.GetSharingLinksList(shareableObject.Web, createIfAbsent: true, delegate(SPSharingLinksList sharingLinksList)
			{
				if (sharingLinksList == null || !sharingLinksList.EnableSharingLink(shareableObject.UniqueId, SPSharingLinksList.DetermineLinkKind(type, isReadWrite), expiration, type == SPShareByLinkHelper.SharingType.Organization))
				{
					bOperationFailed = true;
				}
			});
			if (bOperationFailed)
			{
				ULS.SendTraceTag(8201803u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPShareByLinkImplementation::ShareByLink - [Organization-Shareable-Links] Failed to EnableSharingLink in sharing links list. DocId: {0}, LinkKind: {1}, Expiration: {2}", shareableObject.UniqueId.ToString(), SPSharingLinksList.DetermineLinkKind(type, isReadWrite).ToString(), expiration.HasValue ? expiration.ToString() : "N/A");
				if (type == SPShareByLinkHelper.SharingType.Organization)
				{
					return null;
				}
			}
			if (type == SPShareByLinkHelper.SharingType.Organization && SPFile.ShouldAddItemActivityLog(shareableObject.Item))
			{
				SPFile.WriteItemSharingActivityLog(shareableObject.Item, "SharedLinkCreated", string.Empty, isReadWrite ? "Organization-edit" : "Organization-view");
			}
		}
		else if (type == SPShareByLinkHelper.SharingType.Organization)
		{
			ULS.SendTraceTag(8201804u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPShareByLinkImplementation::ShareByLink - [Organization-Shareable-Links] Flight off, skipping operation. DocId: {0}, LinkKind: {1}, Expiration: {2}", shareableObject.UniqueId.ToString(), SPSharingLinksList.DetermineLinkKind(type, isReadWrite).ToString(), expiration.HasValue ? expiration.ToString() : "N/A");
			return null;
		}
		if (type != SPShareByLinkHelper.SharingType.Organization)
		{
			string guestUserLogin = SPShareByLinkHelper.GetGuestUserLogin(isReadWrite, shareableObject.UniqueId, type);
			SPUser sPUser = shareableObject.Web.SiteUsers.GetByLoginNoThrow(guestUserLogin);
			if (sPUser == null)
			{
				sPUser = ShareByLinkInternal(shareableObject.Web, shareableObject.Item, isReadWrite, type, guestUserLogin);
			}
			else if (!shareableObject.Item.DoesUserHavePermissions(sPUser, (SPBasePermissions)(isReadWrite ? 4 : 1)))
			{
				ULS.SendTraceTag(1435473u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkImplementation.ShareByLink : Share by link user found, but his permissions have been removed behind our back. Let's reshare");
				sPUser = ShareByLinkInternal(shareableObject.Web, shareableObject.Item, isReadWrite, type, guestUserLogin);
			}
			userId = sPUser.ID;
		}
		return SPShareByLinkHelper.FormSharingLink(shareableObject.Web, isReadWrite, shareableObject.IsContainer, shareableObject.UniqueId, userId, expiration, type);
	}

	internal static void UnshareLink(ISPShareableByLinkObject shareableObject, bool isReadWrite, SPShareByLinkHelper.SharingType type)
	{
		if (type < SPShareByLinkHelper.SharingType.Default || type >= SPShareByLinkHelper.SharingType.Max)
		{
			throw new NotSupportedException();
		}
		if (!IsShareableByLink(shareableObject, isReadWrite, type, out var failureReason))
		{
			ThrowAppropriateException(shareableObject.Web, failureReason);
		}
		if (!shareableObject.Item.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
		string guestUserLogin = SPShareByLinkHelper.GetGuestUserLogin(isReadWrite, shareableObject.UniqueId, type);
		ULS.SendTraceTag(1872645u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.ShareByLinkInternal : Request to unshare item {0} in {1} state using guest user {2}", shareableObject.UniqueId, isReadWrite ? "read write" : "read only", guestUserLogin);
		if ((type == SPShareByLinkHelper.SharingType.Default || type == SPShareByLinkHelper.SharingType.Organization) && SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
		{
			bool bOperationFailed = false;
			SPSharingLinksList.GetSharingLinksList(shareableObject.Web, createIfAbsent: true, delegate(SPSharingLinksList sharingLinksList)
			{
				if (sharingLinksList == null || !sharingLinksList.DisableSharingLink(shareableObject.UniqueId, SPSharingLinksList.DetermineLinkKind(type, isReadWrite), null))
				{
					bOperationFailed = true;
				}
			});
			if (bOperationFailed)
			{
				ULS.SendTraceTag(8201805u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPShareByLinkImplementation::UnshareByLink - [Organization-Shareable-Links] Failed to DisableSharingLink in sharing links list. DocId: {0}, LinkKind: {1}, Expiration: {2}", shareableObject.UniqueId.ToString(), SPSharingLinksList.DetermineLinkKind(type, isReadWrite).ToString(), "N/A");
				if (type == SPShareByLinkHelper.SharingType.Organization)
				{
					return;
				}
			}
		}
		else if (type == SPShareByLinkHelper.SharingType.Organization)
		{
			ULS.SendTraceTag(8201806u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPShareByLinkImplementation::UnshareByLink - [Organization-Shareable-Links] Flight off, skipping operation. DocId: {0}, LinkKind: {1}, Expiration: {2}", shareableObject.UniqueId.ToString(), SPSharingLinksList.DetermineLinkKind(type, isReadWrite).ToString(), "N/A");
			return;
		}
		if (type != SPShareByLinkHelper.SharingType.Organization)
		{
			SPWeb sPWeb = shareableObject.Web;
			while (!sPWeb.HasUniqueRoleAssignments && sPWeb.ParentWeb != null)
			{
				sPWeb = sPWeb.ParentWeb;
			}
			SPUser byLoginNoThrow = sPWeb.SiteUsers.GetByLoginNoThrow(guestUserLogin);
			if (byLoginNoThrow == null)
			{
				throw new InvalidOperationException();
			}
			if (type != SPShareByLinkHelper.SharingType.Organization)
			{
				shareableObject.Item.RoleAssignments.Remove(byLoginNoThrow);
				sPWeb.SiteUsers.RemoveShareByLinkGuestUser(guestUserLogin);
			}
		}
		if (SPFile.ShouldAddItemActivityLog(shareableObject.Item))
		{
			SPFile.WriteItemSharingActivityLog(shareableObject.Item, "SharedLinkDisabled", guestUserLogin, isReadWrite ? "edit" : "view");
		}
		ULS.SendTraceTag(1872646u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.ShareByLinkInternal : Successfully unshared item {0}, sharing type {1}", shareableObject.UniqueId, type);
	}

	internal static string GetSharingLink(ISPShareableByLinkObject shareableObject, bool isReadWrite, SPShareByLinkHelper.SharingType type, SPRoleAssignmentCollection roleAssignments = null)
	{
		if (type < SPShareByLinkHelper.SharingType.Default || type >= SPShareByLinkHelper.SharingType.Max)
		{
			throw new NotSupportedException();
		}
		if (!IsShareableByLink(shareableObject, isReadWrite, type, out var failureReason))
		{
			ThrowAppropriateException(shareableObject.Web, failureReason);
		}
		if (!shareableObject.Item.DoesUserHavePermissions((SPBasePermissions)(isReadWrite ? 4 : 1)))
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
		int userId = 0;
		DateTime value = DateTime.MaxValue;
		SharingLinkInfo sharingLinkInfo = null;
		if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
		{
			if (type == SPShareByLinkHelper.SharingType.Organization || VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AnonymousLinkExpiration))
			{
				List<SharingLinkInfo> currentSharingLinks = SPShareByLinkHelper.GetCurrentSharingLinks(shareableObject.Web, shareableObject.UniqueId, isReadWrite, type);
				sharingLinkInfo = SPShareByLinkHelper.FindValidSharingLink(currentSharingLinks, type, isReadWrite);
				if (sharingLinkInfo != null)
				{
					value = sharingLinkInfo.ExpirationDateTime ?? DateTime.MaxValue;
				}
			}
			if (sharingLinkInfo == null && type == SPShareByLinkHelper.SharingType.Organization)
			{
				return null;
			}
		}
		else if (type == SPShareByLinkHelper.SharingType.Organization)
		{
			return null;
		}
		if (type != SPShareByLinkHelper.SharingType.Organization)
		{
			SPUser guestSharingUser = GetGuestSharingUser(shareableObject, isReadWrite, type, roleAssignments);
			if (guestSharingUser == null)
			{
				return null;
			}
			userId = guestSharingUser.ID;
		}
		return SPShareByLinkHelper.FormSharingLink(shareableObject.Web, isReadWrite, shareableObject.IsContainer, shareableObject.UniqueId, userId, value, type);
	}

	private static SPUser GetGuestSharingUser(ISPShareableByLinkObject shareableObject, bool isReadWrite, SPShareByLinkHelper.SharingType type, SPRoleAssignmentCollection roleAssignments = null)
	{
		SPBasePermissions permissions = SPBasePermissions.EmptyMask;
		SPUser guestUserFromRoleAssignments = SPShareByLinkHelper.GetGuestUserFromRoleAssignments(isReadWrite, shareableObject, type, roleAssignments, out permissions);
		if (guestUserFromRoleAssignments == null)
		{
			return null;
		}
		if (shareableObject.Item.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
		{
			SPBasePermissions sPBasePermissions = (SPBasePermissions)(isReadWrite ? 4 : 1);
			if ((permissions & sPBasePermissions) != sPBasePermissions)
			{
				ULS.SendTraceTag(1435474u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "SPShareByLinkImplementation.GetSharingLink : Share by link user found, but his permissions have been removed behind our back.");
				return null;
			}
		}
		return guestUserFromRoleAssignments;
	}

	internal static bool CanManageSharingLink(ISPShareableByLinkObject shareableObject, bool isReadWrite, SPShareByLinkHelper.SharingType type)
	{
		if (!IsShareableByLink(shareableObject, isReadWrite, type, out var _))
		{
			ULS.SendTraceTag(2103122u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.CanManageSharingLink : object is not shareable");
			return false;
		}
		if (!shareableObject.Item.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
		{
			ULS.SendTraceTag(2103123u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.CanManageSharingLink : User doesn't have manage permissions rights");
			return false;
		}
		return true;
	}

	internal static bool CanManageSharingLinkForNewDocument(SPList parentList, bool checkFolder, bool isReadWrite, SPShareByLinkHelper.SharingType type)
	{
		if (!IsShareableByLinkContainer(parentList, isReadWrite, bCanBeEnabled: true, type, out var _))
		{
			ULS.SendTraceTag(2422539u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.CanManageSharingLinkForNewDocument : container is not shareable");
			return false;
		}
		if (!parentList.DoesUserHavePermissions(SPBasePermissions.ManagePermissions, checkFolder))
		{
			ULS.SendTraceTag(2422540u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.CanManageSharingLinkForNewDocument : User doesn't have manage permissions rights");
			return false;
		}
		return true;
	}

	internal static bool CanGetSharingLink(ISPShareableByLinkObject shareableObject, bool isReadWrite, SPShareByLinkHelper.SharingType type)
	{
		if (!IsShareableByLink(shareableObject, isReadWrite, type, out var _))
		{
			ULS.SendTraceTag(2103124u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.CanGetSharingLink : object is not shareable");
			return false;
		}
		if (!shareableObject.Item.DoesUserHavePermissions((SPBasePermissions)(isReadWrite ? 4 : 1)))
		{
			ULS.SendTraceTag(2103125u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.CanGetSharingLink : User doesn't have view / edit list item rights");
			return false;
		}
		return true;
	}

	internal static bool IsShareableByLink(ISPShareableByLinkObject shareableObject, bool isReadWrite, SPShareByLinkHelper.SharingType type, out ShareByLinkFailureReason failureReason)
	{
		failureReason = ShareByLinkFailureReason.None;
		if (shareableObject.Item == null)
		{
			ULS.SendTraceTag(2103127u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : No associated ListItem found for the passed in object");
			return false;
		}
		if (!IsShareableByLinkContainer(shareableObject.Item.ParentList, isReadWrite, type, out failureReason))
		{
			ULS.SendTraceTag(2422541u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : ParentList is not a shareable");
			return false;
		}
		if (shareableObject.Web.DoesUserHavePermissions(SPBasePermissions.EnumeratePermissions))
		{
			SPRoleDefinition sPRoleDefinition = null;
			sPRoleDefinition = ((!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ShareableByLinkFix)) ? shareableObject.Web.RoleDefinitions.GetByType(isReadWrite ? SPRoleType.Contributor : SPRoleType.Reader) : shareableObject.Web.RoleDefinitions.GetByTypeNoThrow(isReadWrite ? SPRoleType.Contributor : SPRoleType.Reader));
			if (sPRoleDefinition == null)
			{
				ULS.SendTraceTag(2103130u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : Contributor or Reader role definition not found");
				return false;
			}
		}
		if (shareableObject.IsContainer && !SPWOPIHost.IsWOPIEnabled(string.Empty, shareableObject.ProgID, SPWOPIAction.Default, isShareByLinkRequest: true))
		{
			ULS.SendTraceTag(2103131u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : The specified container object is not supported by WOPI and so us");
			return false;
		}
		return true;
	}

	private static bool IsShareableByLinkContainer(SPList parentList, bool isReadWrite, SPShareByLinkHelper.SharingType type, out ShareByLinkFailureReason failureReason)
	{
		return IsShareableByLinkContainer(parentList, isReadWrite, bCanBeEnabled: false, type, out failureReason);
	}

	private static bool IsShareableByLinkContainer(SPList parentList, bool isReadWrite, bool bCanBeEnabled, SPShareByLinkHelper.SharingType type, out ShareByLinkFailureReason failureReason)
	{
		failureReason = ShareByLinkFailureReason.None;
		if (parentList == null)
		{
			ULS.SendTraceTag(2422542u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : ParentList is null");
			return false;
		}
		if (type == SPShareByLinkHelper.SharingType.Organization)
		{
			if (SPContext.Current == null || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
			{
				ULS.SendTraceTag(8450325u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : Requested Organization link while CompanyWideSharingLinks flight is DISABLED.");
				return false;
			}
		}
		else if ((bCanBeEnabled && !parentList.ParentWeb.Site.ShareByLinkCanBeEnabled) || (!bCanBeEnabled && !parentList.ParentWeb.Site.ShareByLinkEnabled))
		{
			ULS.SendTraceTag(2103126u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : ShareByLink disabled at SPSite or tenant level");
			return false;
		}
		if (parentList.ForceCheckout && isReadWrite)
		{
			ULS.SendTraceTag(2103128u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : a read-write link can't be generated for force checkout documents");
			failureReason = ShareByLinkFailureReason.ForceCheckoutEditLink;
			return false;
		}
		if (parentList.IsPrivate)
		{
			ULS.SendTraceTag(2155745u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : a link can't be generated for items in private list");
			return false;
		}
		if (parentList is SPDocumentLibrary { IsCatalog: not false })
		{
			ULS.SendTraceTag(2155746u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : a link can't be generated for items in doclibs that are catalog");
			return false;
		}
		if (parentList.IrmEnabled)
		{
			ULS.SendTraceTag(2187553u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : a link can't be generated for items in IrmEnabled list");
			return false;
		}
		if (!parentList.ParentWeb.Site.WebApplication.UseClaimsAuthentication)
		{
			ULS.SendTraceTag(2103129u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.IsShareableByLink : The web app is a non-claims web app - which is not supported");
			return false;
		}
		return true;
	}

	internal static SPUser ShareByLinkInternal(SPWeb web, SPListItem item, bool isReadWrite, SPShareByLinkHelper.SharingType type, string guestUserLogin)
	{
		if (web == null)
		{
			throw SPUtility.GetStandardArgumentNullException("web");
		}
		if (item == null)
		{
			throw SPUtility.GetStandardArgumentNullException("item");
		}
		if (string.IsNullOrEmpty(guestUserLogin))
		{
			throw SPUtility.GetStandardArgumentNullException("guestUserLogin");
		}
		ULS.SendTraceTag(1872647u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.ShareByLinkInternal : Request to share item {0} in {1} state using guest user {2}", item.UniqueId, isReadWrite ? "read write" : "read only", guestUserLogin);
		SPUser sPUser = null;
		if (type != SPShareByLinkHelper.SharingType.Organization)
		{
			SPRoleDefinition byType = web.RoleDefinitions.GetByType(isReadWrite ? SPRoleType.Contributor : SPRoleType.Reader);
			if (byType == null)
			{
				ULS.SendTraceTag(1340256u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Unexpected, "ShareByLinkInternal : SPWeb.RoleDefinitions doesn't contain SPRoleType.Contributor or SPRoleType.Reader role");
				throw new InvalidOperationException();
			}
			sPUser = web.SiteUsers.GetByLoginNoThrow(guestUserLogin);
			if (sPUser == null)
			{
				string guestUserDisplayName = SPShareByLinkHelper.GetGuestUserDisplayName(web, isReadWrite);
				web.SiteUsers.EnsureShareByLinkGuestUser(guestUserLogin, guestUserDisplayName);
				sPUser = web.SiteUsers.GetByLoginNoThrow(guestUserLogin);
			}
			if (!item.HasUniqueRoleAssignments)
			{
				item.BreakRoleInheritance(copyRoleAssignments: true, clearSubscopes: false);
			}
			SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(sPUser);
			sPRoleAssignment.RoleDefinitionBindings.Add(byType);
			SPUserUtility.AddToItemScopeAndLimitedAccessGroups(web, isElevated: false, item, sPUser, sPRoleAssignment);
		}
		ULS.SendTraceTag(1872648u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPShareByLinkHandler.ShareByLinkInternal : Successfully shared item {0}, sharing type {1}", item.UniqueId, type);
		if (item.FileSystemObjectType == SPFileSystemObjectType.File && item.File != null)
		{
			item.File.VersionEvents.Add(SPFileVersionEventType.Share);
		}
		if (SPFile.ShouldAddItemActivityLog(item))
		{
			SPFile.WriteItemSharingActivityLog(item, "SharedLinkCreated", guestUserLogin, isReadWrite ? "edit" : "view");
		}
		return sPUser;
	}
}
