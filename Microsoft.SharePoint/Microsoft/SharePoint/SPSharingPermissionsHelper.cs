using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using Microsoft.Office.Audit.Schema.SLAPI;
using Microsoft.Office.Audit.Schema.SLAPI.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Groups;
using Microsoft.SharePoint.Sharing;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

internal static class SPSharingPermissionsHelper
{
	internal const int UNDEFINED_ROLE = -1;

	internal static void GrantPermissionsBulk(SPWeb web, SPSecurableObject target, List<DocumentSharingKnownPrincipal> principals, SPUserCollection resolvedUsers, bool additivePermissions)
	{
		GrantPermissionsBulk(web, target, principals, resolvedUsers, additivePermissions, propagateAcl: false);
	}

	internal static void GrantPermissionsBulk(SPWeb web, SPSecurableObject target, List<DocumentSharingKnownPrincipal> principals, SPUserCollection resolvedUsers, bool additivePermissions, bool propagateAcl)
	{
		List<string> list = new List<string>();
		foreach (DocumentSharingKnownPrincipal principal in principals)
		{
			if (principal.IsGroup)
			{
				continue;
			}
			if (resolvedUsers != null)
			{
				SPUser byLoginNoThrow = resolvedUsers.GetByLoginNoThrow(principal.LoginName);
				if (byLoginNoThrow != null)
				{
					continue;
				}
			}
			list.Add(principal.LoginName);
		}
		if (list.Count > 0)
		{
			if (resolvedUsers != null)
			{
				foreach (SPUser resolvedUser in resolvedUsers)
				{
					list.Add(resolvedUser.LoginName);
				}
			}
			else
			{
				ULS.SendTraceTag(7094729u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Monitorable, "Null resolvedUsers collection was provided");
			}
			resolvedUsers = web.AllUsers.GetCollectionCore(list.ToArray(), SPUserCollectionFlags.UCF_FetchExtToken | SPUserCollectionFlags.UCF_FetchSTSToken);
		}
		InitializePrincipalsAndRoleDefinitionsBulk(web, principals, resolvedUsers);
		HandleSufficientPermissionsOrBreakInheritanceBulk(target, principals, additivePermissions);
		if (!additivePermissions)
		{
			RemovePrincipalsRoleAssignmentsBulk(target, principals);
		}
		List<SPBasePermissions> requiredPermsForPropagation = (propagateAcl ? GetRequiredPermissionsToPerformAclPropagation(web) : null);
		AddPrincipalsRoleAssignmentsBulk(target, principals, propagateAcl, requiredPermsForPropagation);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("UpdateSharedWithFieldAndRSI", TaggingUtilities.ReserveTag(9183584u), TaggingUtilities.ReserveTag(9183585u), TaggingUtilities.ReserveTag(9183586u));
		try
		{
			List<SPPrincipal> list2 = new List<SPPrincipal>();
			List<SPPrincipal> list3 = new List<SPPrincipal>();
			foreach (DocumentSharingKnownPrincipal principal2 in principals)
			{
				if (!principal2.PrincipalOperationAlreadyFailed && principal2.SharingResult.Status)
				{
					if (principal2.IsIntendedForRemoval)
					{
						list3.Add(principal2.SpPrincipal);
					}
					else
					{
						list2.Add(principal2.SpPrincipal);
					}
				}
			}
			List<string> newlyAddedLoginNames = null;
			List<string> guestUserLoginNames = null;
			SPFieldUserValueCollection sPFieldUserValueCollection = ((SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU28)) ? SPSharedWithHelper.AddPrincipalsToSharedWithField(web, target, list2, out newlyAddedLoginNames, out guestUserLoginNames) : SPSharedWithHelper.AddPrincipalsToSharedWithField(web, target, list2, out newlyAddedLoginNames));
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharingHint))
			{
				SPSharedWithHelper.RemovePrincipalsFromSharedWithField(web, target, list3);
			}
			if (SPContext.Current == null || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharedWithMeIncludeRSI))
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(9183587u), "SharedWithMeIncludeRSI flight is not enabled");
			}
			else if (target is SPListItem sPListItem)
			{
				bool flag = false;
				if (additivePermissions)
				{
					if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU28))
					{
						if (sPFieldUserValueCollection != null)
						{
							List<string> newlyAddedLoginNamesNoGuestUsers = null;
							SPFieldUserValueCollection sPFieldUserValueCollection2 = ExcludeGuestUsers(sPFieldUserValueCollection, newlyAddedLoginNames, guestUserLoginNames, out newlyAddedLoginNamesNoGuestUsers);
							if (sPFieldUserValueCollection2 != null)
							{
								flag = SPSharedWithUserCacheHelper.AddToSharedWithUserCache(web, sPListItem, principals, sPFieldUserValueCollection2, newlyAddedLoginNamesNoGuestUsers);
							}
							else
							{
								sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(9183616u), "Skipping creating RSI item because there aren't any non-external users being shared with");
							}
						}
						else
						{
							sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(9183617u), "No SharedWith users to add to RSI");
						}
					}
					else
					{
						flag = SPSharedWithUserCacheHelper.AddToSharedWithUserCache(web, sPListItem, principals, sPFieldUserValueCollection, newlyAddedLoginNames);
					}
				}
				else
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(9183618u), "Operation is not adding new users to an item so no work to do with RSI");
				}
				if (sPListItem.FileSystemObjectType == SPFileSystemObjectType.File)
				{
					SPFile file = sPListItem.File;
					if (file == null)
					{
						ULS.SendTraceTag(7094730u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "Could not get associated SPFile from list item {0}, web {1}.", sPListItem.UniqueId, web.ID);
					}
					else
					{
						file.VersionEvents.Add(SPFileVersionEventType.Share);
					}
				}
				if (flag)
				{
					sPReliabilityMonitor.Success();
				}
				else
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(9183619u), "Couldn't create or update item in RSI");
				}
			}
			else
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(9183620u), "Invalid or null ListItem");
			}
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(9183621u), ex);
			throw;
		}
	}

	private static SPFieldUserValueCollection ExcludeGuestUsers(SPFieldUserValueCollection sharedWithUsers, List<string> newlyAddedLoginNames, List<string> guestUserLoginNames, out List<string> newlyAddedLoginNamesNoGuestUsers)
	{
		using (new SPMonitoredScope("SPSharingPermissionsHelper.ExcludeGuestUsers: Exclude guest users", TraceSeverity.High, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			if (sharedWithUsers == null || newlyAddedLoginNames == null || guestUserLoginNames == null)
			{
				newlyAddedLoginNamesNoGuestUsers = newlyAddedLoginNames;
				return sharedWithUsers;
			}
			SPFieldUserValueCollection sPFieldUserValueCollection = new SPFieldUserValueCollection();
			newlyAddedLoginNamesNoGuestUsers = new List<string>();
			try
			{
				foreach (SPFieldUserValue sharedWithUser in sharedWithUsers)
				{
					SPUser user = sharedWithUser.User;
					if (user != null)
					{
						ULS.SendTraceTag(9197080u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharingPermissionsHelper.ExcludeGuestUser. User is SPUser, which could be User or Security Group. Name:<name>'{0}'</name>, <name>LoginName:'{1}'</name>, isGuestUser:{2}, principalType:'{3}', Is Title and loginName the same? '{4}'", user.Name, user.LoginName, user.IsShareByEmailGuestUser, user.PrincipalType, user.Name != null && user.Name.Equals(user.LoginName, StringComparison.InvariantCultureIgnoreCase));
						if (!user.IsShareByEmailGuestUser)
						{
							sPFieldUserValueCollection.Add(sharedWithUser);
						}
					}
					else
					{
						ULS.SendTraceTag(9197081u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharingPermissionsHelper.ExcludeGuestUser. Not a SPUser, could be SharePoint group. Is Title and loginName the same? '{0}', <name>Title:'{1}'</name>, LoginName:<name>'{2}'</name>", sharedWithUser.Title != null && sharedWithUser.Title.Equals(sharedWithUser.LoginName, StringComparison.InvariantCultureIgnoreCase), sharedWithUser.Title, sharedWithUser.LoginName);
					}
				}
				foreach (string newlyAddedLoginName in newlyAddedLoginNames)
				{
					if (!guestUserLoginNames.Contains(newlyAddedLoginName))
					{
						newlyAddedLoginNamesNoGuestUsers.Add(newlyAddedLoginName);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(9046037u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "Failed to exclude guest users, exception: {0}", ex);
				throw;
			}
			return sPFieldUserValueCollection;
		}
	}

	internal static void EnsureUniquePermissions(SPSecurableObject target, bool copyRoleAssignments = true)
	{
		if (target != null && !target.HasUniqueRoleAssignments)
		{
			target.BreakRoleInheritance(copyRoleAssignments);
		}
	}

	internal static void AddUsersToGroup(SPGroup group, List<SPUserInfo> userDetails, SPUserCollection resolvedUsers)
	{
		SPUser[] array = null;
		if (resolvedUsers != null && resolvedUsers.Count != 0)
		{
			array = new SPUser[resolvedUsers.Count];
			((ICollection)resolvedUsers).CopyTo((Array)array, 0);
		}
		group.Users.AddCollection(userDetails.ToArray(), array);
		if (SPAuditLog.Enabled)
		{
			SharePointAuditRecord auditEntry = new SharePointAuditRecord();
			auditEntry.Operation = SharePointAuditOperation.UserAddedToGroup.ToString();
			if (group.ParentWeb != null && group.ParentWeb.Site != null)
			{
				auditEntry.ObjectId = group.ParentWeb.Site.Url.ToString();
				auditEntry.Site = group.ParentWeb.Site.SiteId;
			}
			if (group.ParentWeb != null && group.ParentWeb.CurrentUser != null)
			{
				auditEntry.SetUserProperties(group.ParentWeb.CurrentUser.LoginName);
			}
			List<ModifiedProperty> list = new List<ModifiedProperty>();
			list.Add(new ModifiedProperty
			{
				Name = "Name",
				NewValue = group.Name
			});
			ModifiedProperty modifiedProperty = new ModifiedProperty();
			modifiedProperty.Name = "UsersInGroup";
			modifiedProperty.OldValue = string.Empty;
			modifiedProperty.NewValue = ((array != null) ? string.Join(",", array.Select((SPUser usr) => auditEntry.ConvertSpLoginToUserId(usr.LoginName))) : string.Empty);
			list.Add(modifiedProperty);
			auditEntry.ItemType = ItemType.Web.ToString();
			auditEntry.ModifiedProperties = list;
			SPAuditLog.WriteAudit(auditEntry);
		}
	}

	internal static void RemoveUsersFromGroup(SPUserCollection groupUsers, List<SPUserInfo> userInfoList)
	{
		if (groupUsers == null || userInfoList.Count == 0)
		{
			return;
		}
		List<string> list = new List<string>();
		foreach (SPUserInfo userInfo in userInfoList)
		{
			if (groupUsers.GetByLoginNoThrow(userInfo.LoginName) != null)
			{
				list.Add(userInfo.LoginName);
			}
		}
		if (list.Count <= 0)
		{
			return;
		}
		groupUsers.RemoveCollection(list.ToArray());
		if (!SPAuditLog.Enabled)
		{
			return;
		}
		SharePointAuditRecord sharePointAuditRecord = new SharePointAuditRecord();
		sharePointAuditRecord.Operation = SharePointAuditOperation.UserRemovedFromGroup.ToString();
		if (groupUsers.Web != null && groupUsers.Web.CurrentUser != null)
		{
			sharePointAuditRecord.SetUserProperties(groupUsers.Web.CurrentUser.LoginName);
		}
		List<ModifiedProperty> list2 = new List<ModifiedProperty>();
		ModifiedProperty modifiedProperty = new ModifiedProperty();
		modifiedProperty.Name = "UsersInGroup";
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = false;
		foreach (string item in list)
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				stringBuilder.Append(",");
			}
			stringBuilder.Append(item);
		}
		modifiedProperty.OldValue = stringBuilder.ToString();
		modifiedProperty.NewValue = string.Empty;
		list2.Add(modifiedProperty);
		sharePointAuditRecord.ModifiedProperties = list2;
		sharePointAuditRecord.ItemType = ItemType.Web.ToString();
		SPAuditLog.WriteAudit(sharePointAuditRecord);
	}

	internal static bool PrincipalHasSufficientPermissions(SPSecurableObject target, DocumentSharingKnownPrincipal principal)
	{
		SPBasePermissions sPBasePermissions = ((!(principal.SpPrincipal is SPUser user)) ? ((!(principal.SpPrincipal is SPGroup)) ? target.GetUserEffectivePermissions(principal.LoginName) : GetCombinedPermissionsForPrincipal(target, principal.SpPrincipal)) : target.GetUserEffectivePermissionsOptimized(user));
		return (sPBasePermissions & principal.RoleDefinition.BasePermissions) == principal.RoleDefinition.BasePermissions;
	}

	internal static bool UserHasPermissions(SPUser user, SPBasePermissions targetPermissions, SPSecurableObject targetSecurable)
	{
		bool flag = false;
		SPBasePermissions userEffectivePermissionsOptimized = targetSecurable.GetUserEffectivePermissionsOptimized(user);
		return (userEffectivePermissionsOptimized & targetPermissions) == targetPermissions;
	}

	internal static bool PermissionsAreAtLeastContributorLevel(SPBasePermissions proposedPermissions)
	{
		SPBasePermissions sPBasePermissions = SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.DeleteVersions | SPBasePermissions.ManagePersonalViews | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.CreateSSCSite | SPBasePermissions.BrowseDirectories | SPBasePermissions.BrowseUserInfo | SPBasePermissions.AddDelPrivateWebParts | SPBasePermissions.UpdatePersonalWebParts | SPBasePermissions.UseClientIntegration | SPBasePermissions.UseRemoteAPIs | SPBasePermissions.CreateAlerts | SPBasePermissions.EditMyUserInfo;
		return (proposedPermissions & sPBasePermissions) == sPBasePermissions;
	}

	internal static bool UserNeedsExtraPermissions(SPSecurableObject target, string loginName, SPBasePermissions proposedPermissions)
	{
		bool flag = false;
		SPBasePermissions userEffectivePermissions = target.GetUserEffectivePermissions(loginName);
		return (userEffectivePermissions & proposedPermissions) != proposedPermissions;
	}

	internal static bool GroupNeedsExtraPermissions(SPSecurableObject target, SPGroup group, SPBasePermissions proposedPermissions)
	{
		bool flag = false;
		SPBasePermissions combinedPermissionsForPrincipal = GetCombinedPermissionsForPrincipal(target, group);
		return (combinedPermissionsForPrincipal & proposedPermissions) != proposedPermissions;
	}

	internal static bool NeedsExtraPermissions(SPSecurableObject target, SPWeb web, List<SPUserInfo> userInfoList, List<string> userList, List<string> groupList, SPRoleDefinitionBindingCollection roleBindings)
	{
		bool flag = false;
		SPBasePermissions combinedPermissionsFromRoleBindings = GetCombinedPermissionsFromRoleBindings(roleBindings);
		List<string> list = new List<string>();
		list.AddRange(userInfoList.ConvertAll((SPUserInfo user) => user.LoginName));
		list.AddRange(userList);
		foreach (string item in list)
		{
			if (UserNeedsExtraPermissions(target, item, combinedPermissionsFromRoleBindings))
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			SPGroupCollection collection = web.SiteGroups.GetCollection(groupList.ToArray());
			foreach (SPGroup item2 in collection)
			{
				if (GroupNeedsExtraPermissions(target, item2, combinedPermissionsFromRoleBindings))
				{
					flag = true;
					break;
				}
			}
		}
		return flag;
	}

	internal static SPBasePermissions GetCombinedPermissionsForPrincipal(SPSecurableObject securable, SPPrincipal principal)
	{
		SPBasePermissions result = SPBasePermissions.EmptyMask;
		if (principal != null)
		{
			SPRoleAssignmentCollection roleAssignments = securable.RoleAssignments;
			SPRoleAssignment sPRoleAssignment = roleAssignments.TryGetByPrincipalId(principal.ID);
			if (sPRoleAssignment != null)
			{
				SPRoleDefinitionBindingCollection roleDefinitionBindings = sPRoleAssignment.RoleDefinitionBindings;
				result = GetCombinedPermissionsFromRoleBindings(roleDefinitionBindings);
			}
		}
		return result;
	}

	internal static SPBasePermissions GetCombinedPermissionsFromRoleBindings(SPRoleDefinitionBindingCollection principalRoleBindings)
	{
		SPBasePermissions sPBasePermissions = SPBasePermissions.EmptyMask;
		if (principalRoleBindings != null)
		{
			foreach (SPRoleDefinition principalRoleBinding in principalRoleBindings)
			{
				sPBasePermissions |= principalRoleBinding.BasePermissions;
			}
		}
		return sPBasePermissions;
	}

	internal static List<SPBasePermissions> GetRequiredPermissionsToPerformAclPropagation(SPWeb spWeb)
	{
		List<SPBasePermissions> list = new List<SPBasePermissions>();
		list.Add(SPBasePermissions.ManagePermissions);
		if (spWeb != null && SPUtility.IsCompatibilityLevel15Up && spWeb.MembersCanShare)
		{
			SPStandardRoleInformation standardRoleDefinitions = SPStandardRoleInformation.GetStandardRoleDefinitions(spWeb);
			if (standardRoleDefinitions != null && standardRoleDefinitions.Editor != null)
			{
				list.Add(standardRoleDefinitions.Editor.BasePermissions);
			}
		}
		return list;
	}

	internal static IEnumerable<SPRoleDefinition> GetAssociatedRoleDefinitions(SPWeb targetWeb, out int defaultRoleDefinitionId)
	{
		return GetAssociatedRoleDefinitions(targetWeb, usePredefinedRoles: false, out defaultRoleDefinitionId);
	}

	internal static IEnumerable<SPRoleDefinition> GetAssociatedRoleDefinitions(SPWeb targetWeb, bool usePredefinedRoles, out int defaultRoleDefinitionId)
	{
		List<SPRoleDefinition> list = new List<SPRoleDefinition>();
		SPRoleDefinition sPRoleDefinition = null;
		SPRoleDefinition sPRoleDefinition2 = null;
		SPRoleDefinition sPRoleDefinition3 = null;
		int num = -1;
		int num2 = -1;
		if (usePredefinedRoles)
		{
			num2 = SPDocumentSharingManager.GetRoleDefinitionIdFromWeb(targetWeb, Role.View);
			num = SPDocumentSharingManager.GetRoleDefinitionIdFromWeb(targetWeb, Role.Edit);
		}
		foreach (SPRoleDefinition roleDefinition in targetWeb.RoleDefinitions)
		{
			if (roleDefinition.Type != SPRoleType.Guest && (!usePredefinedRoles || roleDefinition.Id == num || roleDefinition.Id == num2))
			{
				if (targetWeb.UseEditRole && roleDefinition.Type == SPRoleType.Editor)
				{
					sPRoleDefinition = roleDefinition;
				}
				if (roleDefinition.Type == SPRoleType.Contributor)
				{
					sPRoleDefinition2 = roleDefinition;
				}
				else if (roleDefinition.Type == SPRoleType.Reader)
				{
					sPRoleDefinition3 = roleDefinition;
				}
				list.Add(roleDefinition);
			}
		}
		if (usePredefinedRoles)
		{
			defaultRoleDefinitionId = num;
		}
		else
		{
			defaultRoleDefinitionId = sPRoleDefinition?.Id ?? sPRoleDefinition2?.Id ?? sPRoleDefinition3?.Id ?? (-1);
		}
		return list;
	}

	internal static SPRoleDefinition GetAssociatedDefaultRoleDefinition(SPWeb targetWeb, bool usePredefinedRoles)
	{
		SPRoleDefinition sPRoleDefinition = null;
		SPRoleDefinition sPRoleDefinition2 = null;
		SPRoleDefinition sPRoleDefinition3 = null;
		if (usePredefinedRoles)
		{
			return SPDocumentSharingManager.GetRoleDefinitionFromWeb(targetWeb, Role.Edit);
		}
		foreach (SPRoleDefinition roleDefinition in targetWeb.RoleDefinitions)
		{
			if (roleDefinition.Type != SPRoleType.Guest)
			{
				if (targetWeb.UseEditRole && roleDefinition.Type == SPRoleType.Editor)
				{
					sPRoleDefinition = roleDefinition;
				}
				if (roleDefinition.Type == SPRoleType.Contributor)
				{
					sPRoleDefinition2 = roleDefinition;
				}
				else if (roleDefinition.Type == SPRoleType.Reader)
				{
					sPRoleDefinition3 = roleDefinition;
				}
			}
		}
		if (sPRoleDefinition == null)
		{
			if (sPRoleDefinition2 == null)
			{
				if (sPRoleDefinition3 == null)
				{
					return null;
				}
				return sPRoleDefinition3;
			}
			return sPRoleDefinition2;
		}
		return sPRoleDefinition;
	}

	internal static void GetUserAndGroupInfoFromResolvedEntities(ArrayList resolvedEntities, out List<string> userList, out List<string> groupList, out List<string> externalUsersList, out List<SPUserInfo> userInfoList)
	{
		userList = new List<string>();
		groupList = new List<string>();
		externalUsersList = new List<string>();
		userInfoList = new List<SPUserInfo>();
		foreach (PickerEntity resolvedEntity in resolvedEntities)
		{
			if (PeopleEditor.FIsEntityFromAcceptAnyEmailAddress(resolvedEntity))
			{
				externalUsersList.Add(resolvedEntity.Key);
				continue;
			}
			if (resolvedEntity.EntityData.ContainsKey(PeopleEditor.PeopleInfo.SPGroupId))
			{
				groupList.Add(resolvedEntity.Key);
				continue;
			}
			userList.Add(resolvedEntity.Key);
			SPUserInfo item = new SPUserInfo
			{
				LoginName = resolvedEntity.Key,
				Email = (string)resolvedEntity.EntityData[PeopleEditor.PeopleInfo.Email],
				Name = resolvedEntity.DisplayText,
				Notes = string.Empty
			};
			userInfoList.Add(item);
		}
	}

	internal static bool ResolvedEntitiesContainGroup(ArrayList resolvedEntities)
	{
		bool flag = false;
		GetUserAndGroupInfoFromResolvedEntities(resolvedEntities, out var _, out var groupList, out var _, out var _);
		return groupList != null && groupList.Count > 0;
	}

	internal static bool FolderSharingLockdownModeEnabled()
	{
		if (SPContext.Current != null)
		{
			return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.FolderSharingLockdownMode);
		}
		return false;
	}

	private static void InitializePrincipalsAndRoleDefinitionsBulk(SPWeb web, List<DocumentSharingKnownPrincipal> principals, SPUserCollection resolvedUsers)
	{
		ULS.SendTraceTag(7094731u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.InitializePrincipalsAndRoleDefinitionsBulk (first pass): Entering method with web.Url={1}", "DocumentSharing", web.Url);
		List<string> list = new List<string>();
		foreach (DocumentSharingKnownPrincipal principal in principals)
		{
			try
			{
				if (principal.PrincipalOperationAlreadyFailed || principal.SharingResult.Status)
				{
					ULS.SendTraceTag(7094732u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.InitializePrincipalsAndRoleDefinitionsBulk (first pass): Something failed for the current principal. PrincipalOperationAlreadyFailed={1}, SharingResult.User={2}, SharingResult.Status={3}", "DocumentSharing", principal.PrincipalOperationAlreadyFailed.ToString(), (principal.SharingResult != null) ? principal.SharingResult.User : string.Empty, (principal.SharingResult != null) ? principal.SharingResult.Status.ToString() : string.Empty);
					continue;
				}
				SPPrincipal sPPrincipal = null;
				if (principal.IsGroup)
				{
					sPPrincipal = web.SiteGroups[principal.LoginName];
					ULS.SendTraceTag(7094733u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.InitializePrincipalsAndRoleDefinitionsBulk (first pass): Tried retrieving group from web's SiteGroups by LoginName:{1}. Group ID:{2}", "DocumentSharing", principal.LoginName, (sPPrincipal != null) ? sPPrincipal.ID.ToString() : "N/A");
					goto IL_0267;
				}
				try
				{
					sPPrincipal = resolvedUsers.GetByLoginNoThrow(principal.LoginName);
					ULS.SendTraceTag(7094734u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.InitializePrincipalsAndRoleDefinitionsBulk (first pass): [resolvedUsers.GetByLoginNoThrow] Tried retrieving group/user from resolvedUsers by LoginName:{1}. Principal ID:{2}", "DocumentSharing", principal.LoginName, (sPPrincipal != null) ? sPPrincipal.ID.ToString() : "N/A");
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7094735u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "{0}.InitializePrincipalsAndRoleDefinitionsBulk (first pass): user not found - {1}:{2}", "DocumentSharing", ex.Message, ex.ToString());
				}
				if (sPPrincipal != null)
				{
					goto IL_0267;
				}
				try
				{
					AddUserToWeb(web, principal.LoginName, principal.PrincipalInfo);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(7094736u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "{0}.InitializePrincipalsAndRoleDefinitionsBulk: user not added - {1}:{2}", "DocumentSharing", ex2.Message, ex2.ToString());
				}
				list.Add(principal.LoginName);
				goto end_IL_004e;
				IL_0267:
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.OM_2381299_GroupSiteEmailResolve) && SPUnifiedGroup.IsUnifiedGroup(sPPrincipal) && sPPrincipal is SPUser)
				{
					SPUser sPUser = sPPrincipal as SPUser;
					if (!SPDocumentSharingManager.IsValidEmail(sPUser.Email))
					{
						if (principal.PrincipalInfo != null && SPDocumentSharingManager.IsValidEmail(principal.PrincipalInfo.Email))
						{
							sPUser.Email = principal.PrincipalInfo.Email;
							ULS.SendTraceTag(8761355u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.High, "{0}.InitializePrincipalsAndRoleDefinitionsBulk: Invalid e-mail address detected '{1}' for unified group: '{2}'. Fixed up address, using principal info, as '{3}'", "DocumentSharing", sPUser.Email, sPUser.Name, principal.PrincipalInfo.Email);
						}
						else
						{
							ULS.SendTraceTag(8761356u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.High, "{0}.InitializePrincipalsAndRoleDefinitionsBulk: Invalid e-mail address detected '{1}' for unified group: '{2}'. E-mail fixup failed.", "DocumentSharing", sPUser.Email, sPUser.Name);
							ULS.SendTraceTag(8761357u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.High, "{0}.InitializePrincipalsAndRoleDefinitionsBulk: Invalid e-mail address also detected in the fallback Principal info: '{1}'", "DocumentSharing", (principal.PrincipalInfo != null) ? principal.PrincipalInfo.Email : null);
						}
					}
					else
					{
						ULS.SendTraceTag(8761358u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.InitializePrincipalsAndRoleDefinitionsBulk: Unified group '{1}' has a valid e-mail address '{2}'.", "DocumentSharing", sPUser.Name, sPUser.Email);
					}
				}
				SPRoleDefinition spRoleDefinition = ((principal.RoleDefinition != null) ? principal.RoleDefinition : SPDocumentSharingManager.GetRoleDefinitionFromWeb(web, principal.SharingRole));
				principal.InitializeSecondPhase(sPPrincipal, spRoleDefinition);
				end_IL_004e:;
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(7094737u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.InitializePrincipalsAndRoleDefinitionsBulk: Caught an exception :  {1}", "DocumentSharing", ex3);
				principal.SetSharingResultFailureAndMessage("InitializePrincipalsAndRoleDefinitionsBulk", ex3);
			}
		}
		if (list.Count == 0)
		{
			return;
		}
		SPUserCollection collection = web.SiteUsers.GetCollection(list.ToArray());
		foreach (DocumentSharingKnownPrincipal principal2 in principals)
		{
			try
			{
				if (principal2.PrincipalOperationAlreadyFailed || principal2.SharingResult.Status || principal2.SpPrincipal != null)
				{
					continue;
				}
				SPPrincipal sPPrincipal2 = null;
				if (!principal2.IsGroup)
				{
					try
					{
						sPPrincipal2 = collection.GetByLoginNoThrow(principal2.LoginName);
					}
					catch (Exception ex4)
					{
						ULS.SendTraceTag(7094738u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "{0}.InitializePrincipalsAndRoleDefinitionsBulk (second pass): user not found - {1}:{2}", "DocumentSharing", ex4.Message, ex4.ToString());
					}
					if (sPPrincipal2 == null)
					{
						ULS.SendTraceTag(7094739u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.VerboseEx, "{0}.InitializePrincipalsAndRoleDefinitionsBulk: user not created - {1}:{2}", "DocumentSharing", SPResource.GetString("UserCreationFailure", principal2.LoginName));
					}
				}
				SPRoleDefinition spRoleDefinition2 = ((principal2.RoleDefinition != null) ? principal2.RoleDefinition : SPDocumentSharingManager.GetRoleDefinitionFromWeb(web, principal2.SharingRole));
				principal2.InitializeSecondPhase(sPPrincipal2, spRoleDefinition2);
			}
			catch (Exception ex5)
			{
				principal2.SetSharingResultFailureAndMessage("InitializePrincipalsAndRoleDefinitionsBulk", ex5);
			}
		}
	}

	private static void AddUserToWeb(SPWeb web, string loginName, SPPrincipalInfo pIn)
	{
		SPPrincipalInfo sPPrincipalInfo = ((pIn != null) ? pIn : SPUtility.ResolvePrincipalInternal(web, null, null, loginName, SPPrincipalType.User | SPPrincipalType.SecurityGroup, SPPrincipalSource.All, null, inputIsEmailOnly: false, alwaysAddWindowsResolver: true));
		if (sPPrincipalInfo == null)
		{
			ULS.SendTraceTag(7094740u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.VerboseEx, "{0}.AddUserToWeb: user not resolved - {1}:{2}", "DocumentSharing", SPResource.GetString("UserCreationFailure", loginName));
		}
		else if (sPPrincipalInfo.PrincipalId < 0)
		{
			web.SiteUsers.Add(sPPrincipalInfo.LoginName, sPPrincipalInfo.Email, sPPrincipalInfo.DisplayName, string.Empty);
		}
	}

	private static void HandleSufficientPermissionsOrBreakInheritanceBulk(SPSecurableObject target, List<DocumentSharingKnownPrincipal> principals, bool additivePermissions)
	{
		bool flag = false;
		foreach (DocumentSharingKnownPrincipal principal in principals)
		{
			try
			{
				if (principal.PrincipalOperationAlreadyFailed || principal.SharingResult.Status)
				{
					ULS.SendTraceTag(7094741u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.HandleSufficientPermissionsOrBreakInheritanceBulk: Something failed for the current principal. PrincipalOperationAlreadyFailed={1}, SharingResult.User={2}, SharingResult.Status={3}", "DocumentSharing", principal.PrincipalOperationAlreadyFailed, (principal.SharingResult != null) ? principal.SharingResult.User : string.Empty, (principal.SharingResult != null) ? principal.SharingResult.Status.ToString() : string.Empty);
				}
				else if (additivePermissions && principal.ValidateExistingPermissions && PrincipalHasSufficientPermissions(target, principal))
				{
					principal.SharingResult.CurrentRole = principal.SharingRole;
					principal.SharingResult.Status = true;
					principal.InitializeShouldSendEmailNotification(shouldSendEmailNotification: true);
					ULS.SendTraceTag(7094742u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.HandleSufficientPermissionsOrBreakInheritanceBulk: Principal already has sufficient permissions for target, SharingResult.User={1}, SharingResult.Status={2}, SharingResult.CurrentRole={3}", "DocumentSharing", (principal.SharingResult != null) ? principal.SharingResult.User : string.Empty, (principal.SharingResult != null) ? principal.SharingResult.Status.ToString() : string.Empty, (principal.SharingResult != null) ? principal.SharingResult.CurrentRole.ToString() : string.Empty);
				}
				else
				{
					flag = true;
				}
			}
			catch (Exception ex)
			{
				principal.SetSharingResultFailureAndMessage("HandleSufficientPermissionsOrBreakInheritanceBulk", ex);
			}
		}
		if (flag)
		{
			EnsureUniquePermissions(target);
			ULS.SendTraceTag(7094743u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.RemoveRoleAssignment:Ensured unique permissions on the target", "DocumentSharing");
		}
	}

	private static void RemovePrincipalsRoleAssignmentsBulk(SPSecurableObject target, List<DocumentSharingKnownPrincipal> principals)
	{
		using (new SPMonitoredScope("SPSharingPermissionsHelper.RemoveRoleAssignmentBulkHelper()"))
		{
			if (target.RoleAssignments == null || target.RoleAssignments.Count <= 0)
			{
				return;
			}
			Dictionary<int, DocumentSharingKnownPrincipal> dictionary = new Dictionary<int, DocumentSharingKnownPrincipal>();
			foreach (DocumentSharingKnownPrincipal principal in principals)
			{
				if (principal.PrincipalOperationAlreadyFailed || principal.SharingResult.Status)
				{
					continue;
				}
				if (principal.SpPrincipal != null)
				{
					try
					{
						if (target.RoleAssignments.TryGetByPrincipalId(principal.SpPrincipal.ID) != null)
						{
							dictionary.Add(principal.SpPrincipal.ID, principal);
						}
					}
					catch (ArgumentException ex)
					{
						ULS.SendTraceTag(7094744u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "{0}.RemoveRoleAssignment:{1}:{2}", "DocumentSharing", ex.Message, ex.ToString());
					}
					continue;
				}
				foreach (SPRoleAssignment roleAssignment in target.RoleAssignments)
				{
					string text = null;
					text = ((!(roleAssignment.Member is SPUser)) ? ((SPGroup)roleAssignment.Member).Name : ((SPUser)roleAssignment.Member).LoginName);
					if (text == principal.LoginName)
					{
						dictionary.Add(principal.PrincipalInfo.PrincipalId, principal);
						break;
					}
				}
			}
			foreach (KeyValuePair<int, DocumentSharingKnownPrincipal> item in dictionary)
			{
				try
				{
					target.RoleAssignments.RemoveMembers(new int[1] { item.Key }, -1, removeFromCurrentScopeOnly: true);
				}
				catch (Exception ex2)
				{
					item.Value.SetSharingResultFailureAndMessage("RemoveRoleAssignmentBulkHelper", ex2);
				}
			}
		}
	}

	private static void AddPrincipalsRoleAssignmentsBulk(SPSecurableObject target, List<DocumentSharingKnownPrincipal> principals, bool propagateAcl, List<SPBasePermissions> requiredPermsForPropagation)
	{
		foreach (DocumentSharingKnownPrincipal principal in principals)
		{
			try
			{
				if (principal.PrincipalOperationAlreadyFailed || principal.SharingResult.Status)
				{
					ULS.SendTraceTag(7094745u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.AddPrincipalsRoleAssignmentsBulk: Something failed for the current principal. PrincipalOperationAlreadyFailed={1}, SharingResult.User={2}, SharingResult.Status={3}", "DocumentSharing", principal.PrincipalOperationAlreadyFailed, (principal.SharingResult != null) ? principal.SharingResult.User : string.Empty, (principal.SharingResult != null) ? principal.SharingResult.Status.ToString() : string.Empty);
				}
				else if (principal.RoleDefinition != null)
				{
					SPRoleAssignment sPRoleAssignment = null;
					sPRoleAssignment = principal.RoleAssigment;
					sPRoleAssignment.RoleDefinitionBindings.Add(principal.RoleDefinition);
					target.RoleAssignments.Add(sPRoleAssignment, propagateAcl, requiredPermsForPropagation);
					principal.SharingResult.CurrentRole = principal.SharingRole;
					principal.SharingResult.Status = true;
					principal.InitializeShouldSendEmailNotification(shouldSendEmailNotification: true);
					ULS.SendTraceTag(7094746u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.AddPrincipalsRoleAssignmentsBulk: Role assignment done for target, SharingResult.User={1}, SharingResult.Status={2}, SharingResult.CurrentRole={3}", "DocumentSharing", (principal.SharingResult != null) ? principal.SharingResult.User : string.Empty, (principal.SharingResult != null) ? principal.SharingResult.Status.ToString() : string.Empty, (principal.SharingResult != null) ? principal.SharingResult.CurrentRole.ToString() : string.Empty);
				}
				else if (principal.SharingRole != Role.None)
				{
					ULS.SendTraceTag(7094747u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "{0}.AddRoleAssignmentBulkHelper:{1}:{2}", "DocumentSharing", SPResource.GetString("CouldNotMakeAUniqueRoleDefinitionName", principal.SharingRole.ToString()), principal.LoginName);
					principal.SetSharingResultFailure();
					principal.SharingResult.Message = "DocumentSharing: " + SPResource.GetString("CouldNotMakeAUniqueRoleDefinitionName", principal.SharingRole.ToString()) + ": " + principal.LoginName;
				}
				else
				{
					principal.SharingResult.CurrentRole = principal.SharingRole;
					principal.SharingResult.Status = true;
					ULS.SendTraceTag(7094748u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "{0}.AddPrincipalsRoleAssignmentsBulk: Role assignment NOT changed for target, SharingResult.User={1}, SharingResult.Status={2}, SharingResult.CurrentRole={3}", "DocumentSharing", (principal.SharingResult != null) ? principal.SharingResult.User : string.Empty, (principal.SharingResult != null) ? principal.SharingResult.Status.ToString() : string.Empty, (principal.SharingResult != null) ? principal.SharingResult.CurrentRole.ToString() : string.Empty);
				}
			}
			catch (Exception ex)
			{
				principal.SetSharingResultFailureAndMessage("AddRoleAssignmentBulk", ex);
			}
		}
	}
}
