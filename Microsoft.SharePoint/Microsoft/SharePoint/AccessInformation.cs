using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Sharing;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class AccessInformation
{
	private struct RolePermissionInformation
	{
		public bool DisplayUser { get; set; }

		public bool HasEditPermission { get; set; }

		public bool HasViewPermission { get; set; }

		public bool DisplayRoleNames { get; set; }

		public string CustomRoleName { get; set; }
	}

	private const int MaxUserCount = 30;

	private bool? shareByLinkEnabled;

	private bool? shareByEmailEnabled;

	private bool elevatedRoleAssignmentsInited;

	private SPRoleAssignmentCollection elevatedRoleAssignments;

	private AccessInformationOptions options;

	private SPSecurableObject securableObject;

	private bool doneParsing;

	private bool foundSecurityGroup;

	private SPUser currentUser;

	private SPWeb currentWeb;

	private bool isSharedWithCurrentUser;

	private bool isSharedWithMany;

	private bool isSharedWithGuest;

	private bool doneCheckIsGuest;

	private Dictionary<int, SPObjectSharingInformationUser> users;

	private bool hasPermissionLevels;

	private bool ExcludeCurrentUser => (options & AccessInformationOptions.ExcludeCurrentUser) == AccessInformationOptions.ExcludeCurrentUser;

	private bool ExcludeSiteAdmin => (options & AccessInformationOptions.ExcludeSiteAdmin) == AccessInformationOptions.ExcludeSiteAdmin;

	private bool ExcludeSecurityGroups => (options & AccessInformationOptions.ExcludeSecurityGroups) == AccessInformationOptions.ExcludeSecurityGroups;

	private bool RetrievePermissionLevels => (options & AccessInformationOptions.RetrievePermissionLevels) == AccessInformationOptions.RetrievePermissionLevels;

	private bool RetrievePermissionLevelsForTeamSite => (options & AccessInformationOptions.RetrievePermissionLevelsForTeamSite) == AccessInformationOptions.RetrievePermissionLevelsForTeamSite;

	private bool ShareByLinkEnabled
	{
		get
		{
			if (!shareByLinkEnabled.HasValue)
			{
				shareByLinkEnabled = currentWeb.Site.ShareByLinkEnabled;
			}
			return shareByLinkEnabled.Value;
		}
	}

	private bool ShareByEmailEnabled
	{
		get
		{
			if (!shareByEmailEnabled.HasValue)
			{
				shareByEmailEnabled = currentWeb.Site.ShareByEmailEnabled;
			}
			return shareByEmailEnabled.Value;
		}
	}

	private bool DoneParsing
	{
		get
		{
			bool result = true;
			if (!doneParsing)
			{
				if (users.Count > 30 || (ExcludeSecurityGroups && foundSecurityGroup))
				{
					isSharedWithMany = true;
					doneParsing = true;
				}
				else
				{
					result = false;
				}
			}
			return result;
		}
		set
		{
			doneParsing = value;
		}
	}

	public bool IsSharedWithCurrentUser
	{
		get
		{
			EnsureACLsAreParsed();
			return isSharedWithCurrentUser;
		}
	}

	public bool IsSharedWithMany
	{
		get
		{
			EnsureACLsAreParsed();
			return isSharedWithMany;
		}
	}

	public bool IsSharedWithGuest
	{
		get
		{
			EnsureACLsAreParsed();
			CheckIsSharedWithGuest();
			return isSharedWithGuest;
		}
	}

	public bool IsSharedWithSecurityGroup
	{
		get
		{
			EnsureACLsAreParsed();
			return foundSecurityGroup;
		}
	}

	public bool HasPermissionLevels
	{
		get
		{
			EnsureACLsAreParsed();
			return hasPermissionLevels;
		}
	}

	public IEnumerable<SPObjectSharingInformationUser> Users
	{
		get
		{
			EnsureACLsAreParsed();
			return users.Values;
		}
	}

	public SPRoleAssignmentCollection ElevatedRoleAssignments
	{
		get
		{
			if (!elevatedRoleAssignmentsInited)
			{
				if (!securableObject.DoesUserHavePermissions(SPBasePermissions.EnumeratePermissions))
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						ReobtainSecurableObjectAfterElevation(securableObject, delegate(SPSecurableObject elevatedSecurable)
						{
							elevatedRoleAssignments = elevatedSecurable.RoleAssignments;
							_ = elevatedRoleAssignments.Count;
						});
					});
				}
				else
				{
					elevatedRoleAssignments = securableObject.RoleAssignments;
				}
				elevatedRoleAssignmentsInited = true;
			}
			return elevatedRoleAssignments;
		}
	}

	private AccessInformation(SPSecurableObject securableObject, SPWeb web, AccessInformationOptions options)
	{
		isSharedWithCurrentUser = false;
		isSharedWithMany = false;
		isSharedWithGuest = false;
		doneCheckIsGuest = false;
		foundSecurityGroup = false;
		hasPermissionLevels = false;
		doneParsing = false;
		currentWeb = web;
		this.securableObject = securableObject;
		this.options = options;
		users = new Dictionary<int, SPObjectSharingInformationUser>();
		IdentifyCurrentUser();
	}

	private bool UserIsRelevant(SPObjectSharingInformationUser sharedUser)
	{
		bool result = true;
		SPUser user = sharedUser.User;
		if (user != null && !user.IsConfidential && !user.IsHidden)
		{
			bool flag = user.ID == 1073741823;
			bool flag2 = currentUser != null && user.ID == currentUser.ID;
			bool isDomainGroup = user.IsDomainGroup;
			bool isShareByLinkGuestUser = user.IsShareByLinkGuestUser;
			bool isShareByEmailGuestUser = user.IsShareByEmailGuestUser;
			bool isSiteAdmin = user.IsSiteAdmin;
			if (flag2)
			{
				isSharedWithCurrentUser = true;
			}
			if (isShareByLinkGuestUser && ShareByLinkEnabled && SPShareByLinkHelper.GetLinkType(user) == SPShareByLinkHelper.SharingType.Default)
			{
				isSharedWithGuest = true;
			}
			if (isDomainGroup)
			{
				foundSecurityGroup = true;
				isSharedWithMany = true;
			}
			if (flag || isShareByLinkGuestUser || (isDomainGroup && ExcludeSecurityGroups) || (flag2 && ExcludeCurrentUser) || (isSiteAdmin && ExcludeSiteAdmin) || (isShareByEmailGuestUser && !ShareByEmailEnabled))
			{
				result = false;
			}
		}
		else if (!RetrievePermissionLevels || sharedUser.Principal.PrincipalType != SPPrincipalType.SharePointGroup)
		{
			result = false;
		}
		return result;
	}

	private void IdentifyCurrentUser()
	{
		SPContext current = SPContext.Current;
		if (current != null)
		{
			SPWeb web = current.Web;
			if (web != null)
			{
				currentUser = web.CurrentUser;
			}
		}
	}

	private void DoParse(SPSecurableObject securable)
	{
		if (!DoneParsing)
		{
			SPWeb sPWeb = currentWeb;
			if (sPWeb != null)
			{
				GetSharedUsers(sPWeb, securable, RetrievePermissionLevels);
			}
			DoneParsing = true;
		}
	}

	private SPRoleDefinition GetRoleDefinitionFromWebByRoleType(SPWeb web, SPRoleType roleType)
	{
		SPRoleDefinition result = null;
		foreach (SPRoleDefinition roleDefinition in web.RoleDefinitions)
		{
			if (roleDefinition != null && roleDefinition.Type == roleType)
			{
				result = roleDefinition;
				break;
			}
		}
		return result;
	}

	private void UpdatePermissionDictionariesFromRoleAssignments(SPWeb web, SPRoleAssignmentCollection roleAssignments, Dictionary<int, RolePermissionInformation> userIdToPermissionInfoMapping, Dictionary<int, List<int>> userIdToGroupIdsMapping)
	{
		SPRoleDefinition roleDefinitionFromWebByRoleType = GetRoleDefinitionFromWebByRoleType(web, SPRoleType.Contributor);
		SPRoleDefinition roleDefinitionFromWebByRoleType2 = GetRoleDefinitionFromWebByRoleType(web, SPRoleType.Reader);
		SPRoleDefinition roleDefinitionFromWebByRoleType3 = GetRoleDefinitionFromWebByRoleType(web, SPRoleType.Editor);
		if (roleDefinitionFromWebByRoleType2 == null || roleDefinitionFromWebByRoleType3 == null || roleDefinitionFromWebByRoleType == null)
		{
			return;
		}
		foreach (SPRoleAssignment roleAssignment in roleAssignments)
		{
			SPPrincipal member = roleAssignment.Member;
			if (member.PrincipalType == SPPrincipalType.SharePointGroup)
			{
				SPGroup sPGroup = (SPGroup)member;
				foreach (SPPrincipal user in sPGroup.Users)
				{
					if (!userIdToGroupIdsMapping.ContainsKey(user.ID))
					{
						userIdToGroupIdsMapping[user.ID] = new List<int>();
					}
					userIdToGroupIdsMapping[user.ID].Add(sPGroup.ID);
				}
			}
			SPRoleDefinitionBindingCollection roleDefinitionBindings = roleAssignment.RoleDefinitionBindings;
			RolePermissionInformation value = default(RolePermissionInformation);
			List<string> list = new List<string>();
			foreach (SPRoleDefinition item in roleDefinitionBindings)
			{
				if ((item.BasePermissions & SPBasePermissions.ViewListItems) == SPBasePermissions.ViewListItems)
				{
					value.DisplayUser = true;
					list.Add(item.Name);
					if (item.Id == roleDefinitionFromWebByRoleType.Id || item.Id == roleDefinitionFromWebByRoleType3.Id)
					{
						value.HasEditPermission = true;
					}
					else if (item.Id == roleDefinitionFromWebByRoleType2.Id)
					{
						value.HasViewPermission = true;
					}
					else
					{
						value.DisplayRoleNames = true;
					}
				}
			}
			if (value.DisplayUser && !member.IsHiddenInUI)
			{
				if (value.DisplayRoleNames)
				{
					value.CustomRoleName = string.Join(", ", list);
				}
				if (!userIdToPermissionInfoMapping.ContainsKey(member.ID))
				{
					userIdToPermissionInfoMapping.Add(member.ID, value);
				}
				else
				{
					userIdToPermissionInfoMapping[member.ID] = value;
				}
			}
		}
	}

	private void GetSharedUsersWithPermissionForTeamSite(SPWeb web, SPSecurableObject securable)
	{
		SPUserCollection sPUserCollection = new SPUserCollection(web, null, securable, null, SPUserCollectionType.UCT_AllUsersInScopeExpanded);
		Dictionary<int, RolePermissionInformation> dictionary = new Dictionary<int, RolePermissionInformation>();
		Dictionary<int, List<int>> dictionary2 = new Dictionary<int, List<int>>();
		SPRoleAssignmentCollection roleAssignments = securable.RoleAssignments;
		UpdatePermissionDictionariesFromRoleAssignments(web, roleAssignments, dictionary, dictionary2);
		foreach (SPUser item in sPUserCollection)
		{
			SPObjectSharingInformationUser sPObjectSharingInformationUser = new SPObjectSharingInformationUser(item);
			if (!UserIsRelevant(sPObjectSharingInformationUser))
			{
				continue;
			}
			if (dictionary.ContainsKey(item.ID))
			{
				RolePermissionInformation rolePermissionInformation = dictionary[item.ID];
				sPObjectSharingInformationUser.HasEditPermission = rolePermissionInformation.HasEditPermission;
				sPObjectSharingInformationUser.HasViewPermission = rolePermissionInformation.HasViewPermission;
				sPObjectSharingInformationUser.CustomRoleNames = rolePermissionInformation.CustomRoleName;
			}
			if (dictionary2.ContainsKey(item.ID))
			{
				foreach (int item2 in dictionary2[item.ID])
				{
					if (!dictionary.ContainsKey(item2))
					{
						continue;
					}
					RolePermissionInformation rolePermissionInformation2 = dictionary[item2];
					sPObjectSharingInformationUser.HasEditPermission |= rolePermissionInformation2.HasEditPermission;
					sPObjectSharingInformationUser.HasViewPermission |= rolePermissionInformation2.HasViewPermission;
					if (rolePermissionInformation2.DisplayRoleNames)
					{
						if (!string.IsNullOrEmpty(sPObjectSharingInformationUser.CustomRoleNames))
						{
							sPObjectSharingInformationUser.CustomRoleNames += ", ";
						}
						sPObjectSharingInformationUser.CustomRoleNames += rolePermissionInformation2.CustomRoleName;
					}
				}
				sPObjectSharingInformationUser.IsMemberOfGroup = true;
			}
			hasPermissionLevels = true;
			users[item.ID] = sPObjectSharingInformationUser;
			if (DoneParsing)
			{
				break;
			}
		}
	}

	private void GetSharedUsers(SPWeb web, SPSecurableObject securable, bool retrievePermissionLevels)
	{
		SPRoleDefinition sPRoleDefinition = null;
		SPRoleDefinition sPRoleDefinition2 = null;
		if (retrievePermissionLevels)
		{
			sPRoleDefinition = SPDocumentSharingManager.GetRoleDefinitionFromWeb(web, Role.Edit);
			sPRoleDefinition2 = SPDocumentSharingManager.GetRoleDefinitionFromWeb(web, Role.View);
			if (sPRoleDefinition == null || sPRoleDefinition2 == null)
			{
				retrievePermissionLevels = false;
			}
		}
		if (!retrievePermissionLevels)
		{
			SPUserCollection sPUserCollection = new SPUserCollection(web, null, securable, null, SPUserCollectionType.UCT_AllUsersInScopeExpanded);
			{
				foreach (SPUser item in sPUserCollection)
				{
					SPObjectSharingInformationUser sPObjectSharingInformationUser = new SPObjectSharingInformationUser(item);
					if (UserIsRelevant(sPObjectSharingInformationUser))
					{
						users[item.ID] = sPObjectSharingInformationUser;
					}
					if (DoneParsing)
					{
						break;
					}
				}
				return;
			}
		}
		if (RetrievePermissionLevelsForTeamSite)
		{
			using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("AccessInformation.GetSharedUsers.RetrievePermissionLevelsForTeamSite", TaggingUtilities.ReserveTag(8153118u), TaggingUtilities.ReserveTag(8153119u), TaggingUtilities.ReserveTag(8153120u)))
			{
				try
				{
					GetSharedUsersWithPermissionForTeamSite(web, securable);
					sPReliabilityMonitor.Success();
					return;
				}
				catch (Exception ex)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8153121u), ex);
					throw;
				}
			}
		}
		SPRoleAssignmentCollection roleAssignments = securable.RoleAssignments;
		Hashtable hashtable = new Hashtable();
		foreach (SPRoleAssignment item2 in roleAssignments)
		{
			SPPrincipal member = item2.Member;
			SPRoleDefinitionBindingCollection roleDefinitionBindings = item2.RoleDefinitionBindings;
			bool hasEditPermission = false;
			bool hasViewPermission = false;
			bool flag = false;
			bool flag2 = false;
			List<string> list = new List<string>();
			foreach (SPRoleDefinition item3 in roleDefinitionBindings)
			{
				if ((item3.BasePermissions & SPBasePermissions.ViewListItems) == SPBasePermissions.ViewListItems)
				{
					flag2 = true;
					list.Add(item3.Name);
					if (item3.Id == sPRoleDefinition.Id)
					{
						hasEditPermission = true;
					}
					else if (item3.Id == sPRoleDefinition2.Id)
					{
						hasViewPermission = true;
					}
					else
					{
						flag = true;
					}
				}
			}
			if (flag2 && !member.IsHiddenInUI && !hashtable.Contains(member.ID))
			{
				SPObjectSharingInformationUser sPObjectSharingInformationUser2 = new SPObjectSharingInformationUser(member);
				if (flag)
				{
					sPObjectSharingInformationUser2.CustomRoleNames = string.Join(", ", list);
				}
				else
				{
					sPObjectSharingInformationUser2.HasEditPermission = hasEditPermission;
					sPObjectSharingInformationUser2.HasViewPermission = hasViewPermission;
				}
				hashtable.Add(member.ID, member);
				if (UserIsRelevant(sPObjectSharingInformationUser2))
				{
					users[member.ID] = sPObjectSharingInformationUser2;
				}
				if (DoneParsing)
				{
					break;
				}
			}
		}
		hasPermissionLevels = true;
	}

	private void EnsureACLsAreParsed()
	{
		DoParse(securableObject);
	}

	private void CheckIsSharedWithGuest()
	{
		if (doneCheckIsGuest || isSharedWithGuest)
		{
			return;
		}
		if (securableObject is SPListItem item)
		{
			SPBasePermissions permissions = SPBasePermissions.EmptyMask;
			ISPShareableByLinkObject iSPShareableByLinkObject = SPShareByLinkHelper.GetISPShareableByLinkObject(item);
			if (iSPShareableByLinkObject != null)
			{
				SPUser guestUserFromRoleAssignments = SPShareByLinkHelper.GetGuestUserFromRoleAssignments(isReadWrite: false, iSPShareableByLinkObject, SPShareByLinkHelper.SharingType.Default, ElevatedRoleAssignments, out permissions);
				if (guestUserFromRoleAssignments != null)
				{
					isSharedWithGuest = true;
				}
				else
				{
					SPUser guestUserFromRoleAssignments2 = SPShareByLinkHelper.GetGuestUserFromRoleAssignments(isReadWrite: true, iSPShareableByLinkObject, SPShareByLinkHelper.SharingType.Default, ElevatedRoleAssignments, out permissions);
					if (guestUserFromRoleAssignments2 != null)
					{
						isSharedWithGuest = true;
					}
				}
			}
		}
		doneCheckIsGuest = true;
	}

	internal static void ReobtainSecurableObjectAfterElevation(SPSecurableObject securable, Action<SPSecurableObject> delegateForElevatedSecurable)
	{
		SPListItem sPListItem = securable as SPListItem;
		SPList sPList = null;
		SPWeb sPWeb = null;
		if (sPListItem != null)
		{
			sPList = sPListItem.ParentList;
			sPWeb = sPList.ParentWeb;
		}
		else
		{
			sPList = securable as SPList;
			sPWeb = ((sPList == null) ? (securable as SPWeb) : sPList.ParentWeb);
		}
		if (sPWeb != null)
		{
			using (SPSite sPSite = new SPSite(SPFarm.Local, new Uri(sPWeb.Site.Url), contextSite: true, SPSecurity.GetDefaultUserToken()))
			{
				using SPWeb sPWeb2 = sPSite.OpenWeb(sPWeb.ID);
				SPSecurableObject sPSecurableObject = null;
				if (sPList == null)
				{
					sPSecurableObject = sPWeb2;
				}
				else
				{
					SPList sPList2 = sPWeb2.Lists[sPList.ID];
					sPSecurableObject = ((sPListItem != null) ? ((SPSecurableObject)sPList2.GetItemById(sPListItem.ID)) : ((SPSecurableObject)sPList2));
				}
				if (sPSecurableObject != null)
				{
					delegateForElevatedSecurable(sPSecurableObject);
				}
				return;
			}
		}
		throw new NotSupportedException();
	}

	public static AccessInformation ParseFromSecurableObject(SPSecurableObject securableObject, SPWeb web, AccessInformationOptions options)
	{
		return new AccessInformation(securableObject, web, options);
	}
}
