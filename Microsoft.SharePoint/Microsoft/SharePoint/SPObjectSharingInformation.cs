using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Sharing;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[ClientCallableType(ServerTypeId = "E7DAE9F6-8CA5-4286-92C8-61941D774C44", Name = "ObjectSharingInformation")]
public class SPObjectSharingInformation
{
	private List<SPObjectSharingInformationUser> SharedWithUsers { get; set; }

	[ClientCallableProperty(SetProperty = false)]
	internal SPObjectSharingInformationUserCollection SharedWithUsersCollection { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool IsSharedWithCurrentUser { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool IsSharedWithMany { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool IsSharedWithSecurityGroup { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool IsSharedWithGuest { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanManagePermissions { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string AnonymousEditLink { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string AnonymousViewLink { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool HasPendingAccessRequests { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string PendingAccessRequestsLink { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanBeShared { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	internal IEnumerable<SharingLinkInfo> SharingLinks { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanBeUnshared { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool HasPermissionLevels { get; private set; }

	[ClientCallable]
	public List<SPObjectSharingInformationUser> GetSharedWithUsers()
	{
		return SharedWithUsers;
	}

	[ClientCallable]
	public static SPObjectSharingInformation GetListItemSharingInformation(Guid listID, int itemID, bool excludeCurrentUser, bool excludeSiteAdmin, bool excludeSecurityGroups, bool retrieveAnonymousLinks, bool retrieveUserInfoDetails, bool checkForAccessRequests)
	{
		SPObjectSharingInformation result = null;
		SPListItem sPListItem = null;
		SPList byId = SPContext.Current.Web.Lists.GetById(listID);
		if (byId != null)
		{
			sPListItem = byId.GetItemById(itemID);
		}
		if (sPListItem != null)
		{
			result = GetObjectSharingInformation(sPListItem, excludeCurrentUser, excludeSiteAdmin, excludeSecurityGroups, retrieveAnonymousLinks, retrieveUserInfoDetails, checkForAccessRequests, retrievePermissionLevels: false);
		}
		return result;
	}

	[ClientCallable]
	public static SPObjectSharingInformation GetWebSharingInformation(bool excludeCurrentUser, bool excludeSiteAdmin, bool excludeSecurityGroups, bool retrieveAnonymousLinks, bool retrieveUserInfoDetails, bool checkForAccessRequests)
	{
		return GetObjectSharingInformation(SPContext.Current.Web, excludeCurrentUser, excludeSiteAdmin, excludeSecurityGroups, retrieveAnonymousLinks, retrieveUserInfoDetails, checkForAccessRequests, retrievePermissionLevels: false);
	}

	[ClientCallableMethod(RESTfulExtensionMethod = true)]
	public static SPObjectSharingInformation GetObjectSharingInformation(SPSecurableObject securableObject, bool excludeCurrentUser, bool excludeSiteAdmin, bool excludeSecurityGroups, bool retrieveAnonymousLinks, bool retrieveUserInfoDetails, bool checkForAccessRequests, bool retrievePermissionLevels)
	{
		return GetObjectSharingInformation2(securableObject, excludeCurrentUser, excludeSiteAdmin, excludeSecurityGroups, retrieveAnonymousLinks, retrieveUserInfoDetails, checkForAccessRequests, retrievePermissionLevels, forceRetrievePermissionLevels: false);
	}

	[ClientCallable]
	internal static SPObjectSharingInformation GetObjectSharingInformationByUrl(string objectUrl, bool excludeCurrentUser, bool excludeSiteAdmin, bool excludeSecurityGroups, bool retrieveAnonymousLinks, bool retrieveUserInfoDetails, bool checkForAccessRequests, bool retrievePermissionLevels)
	{
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialogAPI))
		{
			throw new NotImplementedException();
		}
		ObjectSharingContext objectSharingContext = SPWeb.GetObjectSharingContext(objectUrl, 0, useSimplifiedRoles: false);
		return GetObjectSharingInformation2(objectSharingContext.Securable, excludeCurrentUser, excludeSiteAdmin, excludeSecurityGroups, retrieveAnonymousLinks, retrieveUserInfoDetails, checkForAccessRequests, retrievePermissionLevels, forceRetrievePermissionLevels: false);
	}

	[ClientCallable]
	public static SPObjectSharingInformation GetObjectSharingInformation2(SPSecurableObject securableObject, bool excludeCurrentUser, bool excludeSiteAdmin, bool excludeSecurityGroups, bool retrieveAnonymousLinks, bool retrieveUserInfoDetails, bool checkForAccessRequests, bool retrievePermissionLevels, bool forceRetrievePermissionLevels)
	{
		return GetObjectSharingInformationInternal(securableObject, excludeCurrentUser, excludeSiteAdmin, excludeSecurityGroups, retrieveAnonymousLinks, retrieveUserInfoDetails, checkForAccessRequests, retrievePermissionLevels, forceRetrievePermissionLevels);
	}

	internal static SPObjectSharingInformation GetObjectSharingInformationInternal(SPSecurableObject securableObject, bool excludeCurrentUser, bool excludeSiteAdmin, bool excludeSecurityGroups, bool retrieveAnonymousLinks, bool retrieveUserInfoDetails, bool checkForAccessRequests, bool retrievePermissionLevels, bool forceRetrievePermissionLevels, bool updateSharedWithColumn = true)
	{
		SPListItem listItem = securableObject as SPListItem;
		bool flag = false;
		if (listItem != null && !listItem.DoesUserHavePermissions(SPBasePermissions.ManagePermissions) && SPContext.Current.Web.MembersCanShare)
		{
			using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
			{
				flag = SPMembersCanShareUtility.CanMembersShareDocuments(SPStandardRoleInformation.GetStandardRoleDefinitions(SPContext.Current.Web), SPContext.Current.Web.CurrentUser, listItem);
			}
		}
		securableObject.CheckPermissions(SPBasePermissions.Open);
		AccessInformationOptions accessInformationOptions = AccessInformationOptions.None;
		if (excludeCurrentUser)
		{
			accessInformationOptions |= AccessInformationOptions.ExcludeCurrentUser;
		}
		if (excludeSiteAdmin)
		{
			accessInformationOptions |= AccessInformationOptions.ExcludeSiteAdmin;
		}
		if (excludeSecurityGroups)
		{
			accessInformationOptions |= AccessInformationOptions.ExcludeSecurityGroups;
		}
		SPWeb web = securableObject as SPWeb;
		if (web == null)
		{
			if (securableObject is SPList sPList)
			{
				web = sPList.ParentWeb;
			}
			else if (listItem != null)
			{
				web = listItem.Web;
				SPList parentList = listItem.ParentList;
				if (retrievePermissionLevels && listItem.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
				{
					if (SPDocumentSharingManager.IsDocumentSharingEnabled(parentList))
					{
						accessInformationOptions |= AccessInformationOptions.RetrievePermissionLevels;
					}
					else if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.TeamSiteSharedWithDialogManagePermission))
					{
						accessInformationOptions |= AccessInformationOptions.RetrievePermissionLevels | AccessInformationOptions.RetrievePermissionLevelsForTeamSite;
					}
				}
				else if (forceRetrievePermissionLevels && (listItem.DoesUserHavePermissions(SPBasePermissions.ManagePermissions) || flag))
				{
					accessInformationOptions |= AccessInformationOptions.RetrievePermissionLevels;
				}
			}
		}
		if (web == null)
		{
			throw new InvalidOperationException();
		}
		AccessInformation accessInformation = AccessInformation.ParseFromSecurableObject(securableObject, web, accessInformationOptions);
		SPObjectSharingInformation objectSharingInformation = new SPObjectSharingInformation();
		List<SPObjectSharingInformationUser> users = new List<SPObjectSharingInformationUser>();
		SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(flag, delegate
		{
			users = GetSharingInformationUsers(web, accessInformation, excludeCurrentUser, excludeSiteAdmin);
		});
		if (retrieveUserInfoDetails && users.Count > 0)
		{
			try
			{
				SPList sPList2 = null;
				if (web.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
				{
					sPList2 = web.SiteUserInfoList;
				}
				if (sPList2 != null)
				{
					UpdateUserInfoDetails(users, sPList2);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7094478u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPObjectSharingInformation.GetObjectSharingInformation failed to retrieve user info details: {0}" + ex);
			}
		}
		List<SharingLinkInfo> objectSharingLinks = new List<SharingLinkInfo>();
		bool flag2 = SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks);
		if (flag2)
		{
			SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(flag, delegate
			{
				string text = null;
				if (listItem != null)
				{
					text = listItem.LinkingUrl;
					if (string.IsNullOrEmpty(text))
					{
						text = SPUtility.GetFullUrl(web.Site, web.GetServerRelativeUrlFromUrl(listItem.Url));
					}
					if (!string.IsNullOrEmpty(text))
					{
						objectSharingLinks.Add(new SharingLinkInfo(SharingLinkKind.Direct, null, text, isActive: true));
					}
				}
				bool flag3 = false;
				try
				{
					if (securableObject.DoesUserHavePermissions(SPBasePermissions.ViewListItems))
					{
						text = SPSharingByLinkHelper.GetSharingLink(securableObject, flag3, accessInformation.ElevatedRoleAssignments, SPShareByLinkHelper.SharingType.Organization);
						objectSharingLinks.Add(new SharingLinkInfo(SharingLinkKind.OrganizationView, null, text, !string.IsNullOrEmpty(text)));
					}
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(8201742u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPObjectSharingInformation.GetObjectSharingInformation failed to retrieve Internal {0} link: {1}", flag3 ? "edit" : "view", ex3);
				}
				flag3 = true;
				try
				{
					if (securableObject.DoesUserHavePermissions(SPBasePermissions.EditListItems))
					{
						text = SPSharingByLinkHelper.GetSharingLink(securableObject, flag3, accessInformation.ElevatedRoleAssignments, SPShareByLinkHelper.SharingType.Organization);
						objectSharingLinks.Add(new SharingLinkInfo(SharingLinkKind.OrganizationEdit, null, text, !string.IsNullOrEmpty(text)));
					}
				}
				catch (Exception ex4)
				{
					ULS.SendTraceTag(8201743u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPObjectSharingInformation.GetObjectSharingInformation failed to retrieve Internal {0} link: {1}", flag3 ? "edit" : "view", ex4);
				}
			});
		}
		string anonymousEditLink = string.Empty;
		string anonymousViewLink = string.Empty;
		if (retrieveAnonymousLinks && accessInformation.IsSharedWithGuest)
		{
			SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(flag, delegate
			{
				try
				{
					if (securableObject.DoesUserHavePermissions(SPBasePermissions.EditListItems))
					{
						anonymousEditLink = SPSharingByLinkHelper.GetSharingLink(securableObject, readWrite: true, accessInformation.ElevatedRoleAssignments);
					}
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(7094479u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPObjectSharingInformation.GetObjectSharingInformation failed to retrieve anonymous EDIT link: {0}" + ex3);
				}
				try
				{
					if (securableObject.DoesUserHavePermissions(SPBasePermissions.ViewListItems))
					{
						anonymousViewLink = SPSharingByLinkHelper.GetSharingLink(securableObject, readWrite: false, accessInformation.ElevatedRoleAssignments);
					}
				}
				catch (Exception ex4)
				{
					ULS.SendTraceTag(7094480u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPObjectSharingInformation.GetObjectSharingInformation failed to retrieve anonymous VIEW link: {0}" + ex4);
				}
			});
		}
		if (retrieveAnonymousLinks && flag2)
		{
			objectSharingLinks.Add(new SharingLinkInfo(SharingLinkKind.AnonymousView, null, anonymousViewLink, !string.IsNullOrEmpty(anonymousViewLink)));
			objectSharingLinks.Add(new SharingLinkInfo(SharingLinkKind.AnonymousEdit, null, anonymousEditLink, !string.IsNullOrEmpty(anonymousEditLink)));
		}
		bool hasPendingAccessRequests = false;
		string pendingAccessRequestsLink = string.Empty;
		if (checkForAccessRequests)
		{
			try
			{
				SPWeb firstUniqueAncestorWeb = web.FirstUniqueAncestorWeb;
				WebAccessRequestsPromptStatus webAccessRequestsPromptStatus = SPAccessRequestsUtility.GetWebAccessRequestsPromptStatus(firstUniqueAncestorWeb);
				if (webAccessRequestsPromptStatus.ShouldPromptUserForPendingAccessRequests)
				{
					hasPendingAccessRequests = true;
					pendingAccessRequestsLink = SPAccessRequestsUtility.GetUrlToPendingRequestsPage(firstUniqueAncestorWeb, SPAccessRequestsUtility.RequestsPageType.PendingRequestsAndInvitations);
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(7094481u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPObjectSharingInformation.GetObjectSharingInformation failed to retrieve pending access requests: {0}" + ex2);
			}
		}
		objectSharingInformation.SharedWithUsers = users;
		objectSharingInformation.SharedWithUsersCollection = new SPObjectSharingInformationUserCollection(users);
		objectSharingInformation.IsSharedWithCurrentUser = accessInformation.IsSharedWithCurrentUser;
		objectSharingInformation.IsSharedWithMany = accessInformation.IsSharedWithMany;
		objectSharingInformation.IsSharedWithSecurityGroup = accessInformation.IsSharedWithSecurityGroup;
		objectSharingInformation.IsSharedWithGuest = accessInformation.IsSharedWithGuest;
		SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(flag, delegate
		{
			objectSharingInformation.CanManagePermissions = securableObject.DoesUserHavePermissions(SPBasePermissions.ManagePermissions);
		});
		if (flag2)
		{
			objectSharingInformation.SharingLinks = objectSharingLinks;
		}
		objectSharingInformation.AnonymousEditLink = anonymousEditLink;
		objectSharingInformation.AnonymousViewLink = anonymousViewLink;
		objectSharingInformation.HasPendingAccessRequests = hasPendingAccessRequests;
		objectSharingInformation.PendingAccessRequestsLink = pendingAccessRequestsLink;
		objectSharingInformation.HasPermissionLevels = accessInformation.HasPermissionLevels;
		objectSharingInformation.CanBeShared = CanShareSecurableObject(securableObject);
		objectSharingInformation.CanBeUnshared = CanUnshareSecurableObject(securableObject);
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharingHint) && updateSharedWithColumn)
		{
			SPSharedWithHelper.RemovePrincipalsFromSharedWithField(web, securableObject, null);
		}
		return objectSharingInformation;
	}

	[ClientCallable]
	public static UserSharingCapabilities CanCurrentUserShare(string docId)
	{
		UserSharingCapabilities userSharingCapabilities = UserSharingCapabilities.None;
		if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CanCurrentUserShare))
		{
			return CanCurrentUserShareDocument(docId);
		}
		ULS.SendTraceTag(7094482u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPObjectSharingInformation.CanCurrentUserShare called when the flight is off.");
		throw new NotSupportedException();
	}

	[ClientCallable]
	internal static UserSharingCapabilities CanCurrentUserShareRemote(string docId)
	{
		UserSharingCapabilities result = UserSharingCapabilities.None;
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPObjectSharingInformation.CanCurrentUserShareRemote", TaggingUtilities.ReserveTag(7094483u), TaggingUtilities.ReserveTag(7094484u), TaggingUtilities.ReserveTag(7094485u)))
		{
			if (SPContext.Current == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7094488u), "SPObjectSharingInformation.CanCurrentUserShareRemote error: SPContext.Current is null");
				throw new InvalidOperationException();
			}
			if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CanCurrentUserShare))
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7094487u), "SPObjectSharingInformation.CanCurrentUserShareRemote error: CanCurrentUserShare flight is off");
				return UserSharingCapabilities.None;
			}
			try
			{
				if (SPUtility.CheckSPMountPointSecurity(bThrow: true))
				{
					result = CanCurrentUserShareDocument(docId, useContext: false);
				}
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7094486u), ex);
				throw;
			}
		}
		return result;
	}

	internal static UserSharingCapabilities CanCurrentUserShareDocument(string docId)
	{
		return CanCurrentUserShareDocument(docId, useContext: true);
	}

	internal static UserSharingCapabilities CanCurrentUserShareDocument(string docId, bool useContext)
	{
		UserSharingCapabilities result = UserSharingCapabilities.None;
		DocumentInformation documentInfo = new DocumentInformation(docId, useContext);
		if (documentInfo.IsShareByEmailSupported)
		{
			result |= UserSharingCapabilities.CanShareExternally;
		}
		if (documentInfo.IsDocumentSharingSupported)
		{
			Role role = DocumentInformation.MapToRole(documentInfo.Securable.EffectiveBasePermissions);
			if (role == Role.Owner || documentInfo.MembersCanShare)
			{
				result |= UserSharingCapabilities.CanShareInternally;
				SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(documentInfo.MembersCanShare, delegate
				{
					if (documentInfo.IsShareByLinkSupported && documentInfo.Securable != null && documentInfo.ListItem != null)
					{
						ISPShareableByLinkObject iSPShareableByLinkObject = SPShareByLinkHelper.GetISPShareableByLinkObject(documentInfo.ListItem);
						if (iSPShareableByLinkObject != null)
						{
							if (iSPShareableByLinkObject.CanGetSharingLink(isReadWrite: false))
							{
								result |= UserSharingCapabilities.CanUseReadonlyLink;
							}
							if (iSPShareableByLinkObject.CanManageSharingLink(isReadWrite: false))
							{
								result |= UserSharingCapabilities.CanManageReadonlyLink;
							}
							if (iSPShareableByLinkObject.CanGetSharingLink(isReadWrite: true))
							{
								result |= UserSharingCapabilities.CanUseReadWriteLink;
							}
							if (iSPShareableByLinkObject.CanManageSharingLink(isReadWrite: true))
							{
								result |= UserSharingCapabilities.CanManageReadWriteLink;
							}
						}
					}
					if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks) && documentInfo.Securable != null && documentInfo.ListItem != null)
					{
						ISPShareableByLinkObject iSPShareableByLinkObject2 = SPShareByLinkHelper.GetISPShareableByLinkObject(documentInfo.ListItem);
						if (iSPShareableByLinkObject2 != null)
						{
							if (iSPShareableByLinkObject2.CanGetSharingLink(isReadWrite: false, SPShareByLinkHelper.SharingType.Organization))
							{
								result |= UserSharingCapabilities.CanUseOrganizationReadonlyLink;
							}
							if (iSPShareableByLinkObject2.CanManageSharingLink(isReadWrite: false, SPShareByLinkHelper.SharingType.Organization))
							{
								result |= UserSharingCapabilities.CanManageOrganizationReadonlyLink;
							}
							if (iSPShareableByLinkObject2.CanGetSharingLink(isReadWrite: true, SPShareByLinkHelper.SharingType.Organization))
							{
								result |= UserSharingCapabilities.CanUseOrganizationReadWriteLink;
							}
							if (iSPShareableByLinkObject2.CanManageSharingLink(isReadWrite: true, SPShareByLinkHelper.SharingType.Organization))
							{
								result |= UserSharingCapabilities.CanManageOrganizationReadWriteLink;
							}
						}
					}
				});
			}
		}
		return result;
	}

	internal static bool CanShareSecurableObject(SPSecurableObject securableObject)
	{
		if (securableObject is SPListItem sPListItem && SPSharingPermissionsHelper.FolderSharingLockdownModeEnabled() && sPListItem.FileSystemObjectType == SPFileSystemObjectType.Folder && !sPListItem.ServerRedirected)
		{
			SPBasePermissions sPBasePermissions = SPBasePermissions.EmptyMask;
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU30))
			{
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
				{
					SPSite site = sPListItem.Web.Site;
					SPRoleDefinitionCollection roleDefinitions = site.RootWeb.RoleDefinitions;
					SPRoleDefinition byType = roleDefinitions.GetByType(SPRoleType.Guest);
					sPBasePermissions = byType.BasePermissions;
				}
			}
			else
			{
				SPSite site2 = sPListItem.Web.Site;
				SPRoleDefinitionCollection roleDefinitions2 = site2.RootWeb.RoleDefinitions;
				SPRoleDefinition byType2 = roleDefinitions2.GetByType(SPRoleType.Guest);
				sPBasePermissions = byType2.BasePermissions;
			}
			if ((sPBasePermissions & SPBasePermissions.ViewFormPages) != SPBasePermissions.ViewFormPages)
			{
				ULS.SendTraceTag(7094489u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPObjectSharingInformation.CanShareSecurableObject called. The folder cannot be shared as the flight is on, the folder is not server redirected and limited acess lockdown mode is on.");
				return false;
			}
		}
		return true;
	}

	internal static bool CanUnshareSecurableObject(SPSecurableObject securableObject)
	{
		if (!(securableObject is SPListItem sPListItem))
		{
			return false;
		}
		if (!SPSharingUtility.IsStopSharingFlightEnabled())
		{
			return false;
		}
		if (sPListItem.FileSystemObjectType == SPFileSystemObjectType.Folder)
		{
			return false;
		}
		if (!sPListItem.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
		{
			return false;
		}
		return true;
	}

	internal static void GetUserInfoDetails(SPUser user, SPListItem userInfoListItem, out string fullName, out string pictureUrl, out string jobTitle, out string department, out string sipAddress, out bool isSiteAdmin, out bool isDomainGroup)
	{
		fullName = user.Name;
		pictureUrl = string.Empty;
		jobTitle = string.Empty;
		department = string.Empty;
		sipAddress = string.Empty;
		isSiteAdmin = false;
		isDomainGroup = user.Groups.User.IsDomainGroup;
		string empty = string.Empty;
		if (userInfoListItem.Fields.ContainsField("Picture"))
		{
			empty = (string)userInfoListItem["Picture"];
			if (!string.IsNullOrEmpty(empty))
			{
				SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(empty);
				pictureUrl = sPFieldUrlValue.Url;
			}
			if (string.IsNullOrEmpty(pictureUrl) || pictureUrl.EndsWith("person.gif", StringComparison.OrdinalIgnoreCase))
			{
				pictureUrl = string.Empty;
			}
		}
		if (userInfoListItem.Fields.ContainsField("JobTitle"))
		{
			jobTitle = (string)userInfoListItem["JobTitle"];
		}
		if (userInfoListItem.Fields.ContainsField("Department"))
		{
			department = (string)userInfoListItem["Department"];
		}
		if (userInfoListItem.Fields.ContainsField("SipAddress"))
		{
			sipAddress = (string)userInfoListItem["SipAddress"];
		}
		if (userInfoListItem.Fields.ContainsField("IsSiteAdmin"))
		{
			isSiteAdmin = (bool)userInfoListItem["IsSiteAdmin"];
		}
	}

	private static void UpdateUserInfoDetails(List<SPObjectSharingInformationUser> users, SPList userInfoList)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<OrderBy Override=\"TRUE\"><FieldRef Name=\"ID\"/></OrderBy><Where><In><FieldRef Name=\"ID\"/><Values>");
		foreach (SPObjectSharingInformationUser user in users)
		{
			stringBuilder.Append("<Value Type=\"Counter\">");
			stringBuilder.Append(user.ID.ToString(CultureInfo.InvariantCulture));
			stringBuilder.Append("</Value>");
		}
		stringBuilder.Append("</Values></In></Where>");
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = stringBuilder.ToString();
		sPQuery.ViewFields = "<FieldRef Name=\"ID\"/><FieldRef Name=\"JobTitle\"/><FieldRef Name=\"Picture\"/><FieldRef Name=\"Department\"/><FieldRef Name=\"SipAddress\"/><FieldRef Name=\"IsSiteAdmin\"/>";
		sPQuery.ViewFieldsOnly = true;
		sPQuery.RowLimit = 100u;
		SPListItemCollection items = userInfoList.GetItems(sPQuery);
		foreach (SPObjectSharingInformationUser user2 in users)
		{
			SPListItem itemById = items.GetItemById(user2.ID);
			GetUserInfoDetails(user2.User, itemById, out var _, out var pictureUrl, out var jobTitle, out var department, out var sipAddress, out var isSiteAdmin, out var isDomainGroup);
			user2.Picture = pictureUrl;
			user2.JobTitle = jobTitle;
			user2.Department = department;
			user2.SipAddress = sipAddress;
			user2.IsSiteAdmin = isSiteAdmin;
			user2.IsDomainGroup = isDomainGroup;
		}
	}

	private static List<SPObjectSharingInformationUser> GetSharingInformationUsers(SPWeb web, AccessInformation accessInformation, bool excludeCurrentUser, bool excludeSiteAdmin)
	{
		Hashtable hashtable = new Hashtable();
		List<SPObjectSharingInformationUser> list = new List<SPObjectSharingInformationUser>();
		SPUser currentUser = web.CurrentUser;
		if (currentUser == null)
		{
			if (web.Site.ReadOnly)
			{
				ULS.SendTraceTag(7094490u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPObjectSharingInformation::GetSharingInformationUsers: web.CurrentUser is null because the site is readonly. Not adding the site administrators to the user collection.");
			}
			else
			{
				ULS.SendTraceTag(7094491u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPObjectSharingInformation::GetSharingInformationUsers: web.CurrentUser is null. Not adding the site administrators to the user collection.");
			}
		}
		else if (!excludeSiteAdmin && currentUser.IsSiteAuditor)
		{
			SPUserCollection siteAdministrators = web.SiteAdministrators;
			foreach (SPUser item in siteAdministrators)
			{
				SPObjectSharingInformationUser sPObjectSharingInformationUser = new SPObjectSharingInformationUser(item);
				if (!hashtable.Contains(sPObjectSharingInformationUser.ID) && (!excludeCurrentUser || sPObjectSharingInformationUser.ID != currentUser.ID))
				{
					hashtable.Add(sPObjectSharingInformationUser.ID, sPObjectSharingInformationUser);
					list.Add(sPObjectSharingInformationUser);
				}
			}
		}
		foreach (SPObjectSharingInformationUser user in accessInformation.Users)
		{
			if (!hashtable.Contains(user.ID))
			{
				hashtable.Add(user.ID, user);
				list.Add(user);
			}
		}
		return list;
	}
}
