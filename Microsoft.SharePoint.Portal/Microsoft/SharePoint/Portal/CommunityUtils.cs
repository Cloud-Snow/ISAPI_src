using System;
using System.Globalization;
using System.Security.Principal;
using System.Text;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.ReputationModel;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal;

internal static class CommunityUtils
{
	internal static Guid HashTagsFieldGuid = new Guid("{7C0BA659-E1C0-45D8-91F1-8B96D1D48BA7}");

	internal static string HashTagsFieldInternalName = "HashTags";

	internal static Guid HashTagsTermSetId = new Guid("3CEB0050-69A1-40E7-A427-83E2FAC80C27");

	public static void CreateDefaultAssociatedGroups(SPWeb web)
	{
		if (!web.IsRootWeb && !web.HasUniqueRoleAssignments)
		{
			return;
		}
		if (!web.IsRootWeb && !web.HasUniqueRoleDefinitions)
		{
			ULS.SendTraceTag(791833u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Breaking role definition inheritance to be able to create moderate role for web: {0}", web.Url);
			web.RoleDefinitions.BreakInheritance(CopyRoleDefinitions: true, KeepRoleAssignments: true);
		}
		web.CreateDefaultAssociatedGroups(null, null, web.Title);
		if (GetModeratorsGroup(web) == null)
		{
			ULS.SendTraceTag(791834u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Moderators group does npt exist. Creating moderators group for web: {0}", web.Url);
			string name = string.Format(web.UICulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_ModeratorsGroupName, web.UICulture), new object[1] { web.Title });
			name = NormalizeSharePointGroupName(name, web.Title);
			string text = string.Format(web.UICulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_ModeratorsGroupDescription, web.UICulture), new object[1] { web.Title });
			string groupDescRichText = string.Format(web.UICulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_ModeratorsGroupDescription, web.UICulture), new object[1] { string.Format(CultureInfo.CurrentCulture, CommunitiesConstants.CommunityGroupDescLinkFormat, new object[2]
			{
				SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(web.ServerRelativeUrl, allowHashParameter: false)),
				SPHttpUtility.HtmlEncode(web.Title)
			}) });
			web.SiteGroups.Add(name, web.AssociatedOwnerGroup, null, text);
			SPGroup sPGroup = web.SiteGroups[name];
			string value = (string)web.AllProperties[CommunitiesConstants.MKEY_AssociateGroups] + CommunitiesConstants.AssociateGroupSeparator + sPGroup.ID.ToString(CultureInfo.InvariantCulture);
			web.AllProperties[CommunitiesConstants.MKEY_AssociateGroups] = value;
			web.AllProperties[CommunitiesConstants.MKEY_CreatedAssociateGroups] = value;
			SPRoleDefinition moderateRole = GetModerateRole(web);
			if (moderateRole == null)
			{
				ULS.SendTraceTag(791835u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Moderate role does not exist. Creating moderate role for web: {0}", web.Url);
				moderateRole = new SPRoleDefinition();
				moderateRole.Name = StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_ModerateRoleName, web.UICulture);
				moderateRole.Description = StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_ModerateRoleDescription, web.UICulture);
				SPRoleDefinition byType = web.RoleDefinitions.GetByType(SPRoleType.Contributor);
				moderateRole.BasePermissions = byType.BasePermissions | SPBasePermissions.ManageLists | SPBasePermissions.CancelCheckout;
				web.RoleDefinitions.Add(moderateRole);
			}
			UpdateGroupDescInUserInfoList(web, sPGroup, text, groupDescRichText);
			GrantPermissionsToGroup(web, sPGroup, GetModerateRole(web));
		}
		web.Update();
	}

	private static void UpdateGroupDescInUserInfoList(SPWeb web, SPGroup group, string groupDesc, string groupDescRichText)
	{
		SPFieldMultiLineText sPFieldMultiLineText = null;
		try
		{
			SPField sPField = web.SiteUserInfoList.Fields[SPBuiltInFieldId.Notes];
			sPFieldMultiLineText = sPField as SPFieldMultiLineText;
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(1061197u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityUtils.UpdateGroupDescInUserInfoList: Notes field does not exist on the user info list for web: {0}", web.Url);
		}
		if (sPFieldMultiLineText != null)
		{
			string empty = string.Empty;
			empty = ((!sPFieldMultiLineText.RichText) ? groupDesc : groupDescRichText);
			SPListItem itemByIdSelectedFields = web.SiteUserInfoList.GetItemByIdSelectedFields(group.ID);
			itemByIdSelectedFields[sPFieldMultiLineText.InternalName] = empty;
			itemByIdSelectedFields.Update();
		}
	}

	private static string NormalizeSharePointGroupName(string name, string webTitle)
	{
		name = name.Trim();
		checked
		{
			int num = name.Length - CommunitiesConstants.MaxTPTextLength;
			if (num > 0)
			{
				name = name.Replace(webTitle, webTitle.Substring(0, webTitle.Length - num));
				if (name.Length > CommunitiesConstants.MaxTPTextLength)
				{
					name = name.Substring(0, CommunitiesConstants.MaxTPTextLength);
				}
			}
			char[] array = name.ToCharArray();
			for (int i = 0; i < array.Length; i++)
			{
				if (CommunitiesConstants.IllegalCharsInGroupName.IndexOf(array[i]) >= 0)
				{
					array[i] = '_';
				}
			}
			return new string(array);
		}
	}

	private static SPGroup GetSPGroup(SPWeb web, string groupName)
	{
		SPGroup result = null;
		int count = web.SiteGroups.Count;
		for (int i = 0; i < count; i = checked(i + 1))
		{
			if (string.Compare(web.SiteGroups[i].Name, groupName, ignoreCase: true, web.UICulture) == 0)
			{
				result = web.SiteGroups[i];
				break;
			}
		}
		return result;
	}

	private static SPGroup GetModeratorsGroup(SPWeb web)
	{
		string name = string.Format(web.UICulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_ModeratorsGroupName, web.UICulture), new object[1] { web.Title });
		name = NormalizeSharePointGroupName(name, web.Title);
		return GetSPGroup(web, name);
	}

	private static SPRoleDefinition GetSPRoleDefinition(SPWeb web, string roleName)
	{
		SPRoleDefinition result = null;
		int count = web.RoleDefinitions.Count;
		for (int i = 0; i < count; i = checked(i + 1))
		{
			if (string.Compare(web.RoleDefinitions[i].Name, roleName, ignoreCase: true, web.UICulture) == 0)
			{
				result = web.RoleDefinitions[i];
				break;
			}
		}
		return result;
	}

	private static SPRoleDefinition GetModerateRole(SPWeb web)
	{
		string stringWithCultureInfo = StringResourceManager.GetStringWithCultureInfo(LocStringId.Communities_ModerateRoleName, web.UICulture);
		return GetSPRoleDefinition(web, stringWithCultureInfo);
	}

	private static void GrantPermissionsToGroup(SPWeb web, SPGroup group, SPRoleDefinition roleDefinition)
	{
		SPRoleDefinitionBindingCollection sPRoleDefinitionBindingCollection = new SPRoleDefinitionBindingCollection();
		sPRoleDefinitionBindingCollection.Add(roleDefinition);
		SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(group);
		sPRoleAssignment.ImportRoleDefinitionBindings(sPRoleDefinitionBindingCollection);
		web.RoleAssignments.AddToCurrentScopeOnly(sPRoleAssignment);
	}

	public static void BreakRoleInheritance(SPList list)
	{
		if (!list.HasUniqueRoleAssignments)
		{
			list.BreakRoleInheritance(copyRoleAssignments: false, clearSubscopes: false);
		}
	}

	public static void GrantListPermissionsToGroup(SPWeb web, SPList list, SPGroup group, SPRoleType roleType)
	{
		GrantListPermissionsToGroup(list, group, web.RoleDefinitions.GetByType(roleType));
	}

	public static void GrantListPermissionsToGroup(SPList list, SPGroup group, SPRoleDefinition roleDefinition)
	{
		SPRoleDefinitionBindingCollection sPRoleDefinitionBindingCollection = new SPRoleDefinitionBindingCollection();
		sPRoleDefinitionBindingCollection.Add(roleDefinition);
		SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(group);
		sPRoleAssignment.ImportRoleDefinitionBindings(sPRoleDefinitionBindingCollection);
		list.RoleAssignments.AddToCurrentScopeOnly(sPRoleAssignment);
	}

	public static void SetupPermissionsForList(SPWeb web, SPList list)
	{
		if (web.IsRootWeb || web.HasUniqueRoleAssignments)
		{
			BreakRoleInheritance(list);
			SPGroup associatedOwnerGroup = web.AssociatedOwnerGroup;
			if (associatedOwnerGroup != null)
			{
				GrantListPermissionsToGroup(web, list, associatedOwnerGroup, SPRoleType.Administrator);
			}
			SPGroup associatedMemberGroup = web.AssociatedMemberGroup;
			if (associatedMemberGroup != null)
			{
				GrantListPermissionsToGroup(web, list, associatedMemberGroup, SPRoleType.Reader);
			}
			SPGroup associatedVisitorGroup = web.AssociatedVisitorGroup;
			if (associatedVisitorGroup != null)
			{
				GrantListPermissionsToGroup(web, list, associatedVisitorGroup, SPRoleType.Reader);
			}
			SPGroup moderatorsGroup = GetModeratorsGroup(web);
			SPRoleDefinition moderateRole = GetModerateRole(web);
			if (moderatorsGroup != null && moderateRole != null)
			{
				GrantListPermissionsToGroup(list, moderatorsGroup, moderateRole);
			}
			list.AnonymousPermMask64 = SPBasePermissions.ViewListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages;
			list.Update();
		}
	}

	public static void AddToFollowedContent(SPWeb web)
	{
		ULS.SendTraceTag(1704083u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityUtils.AddSPWebToFollowedContent(): Adding web {0} to the current user's followed content", web.Url);
		try
		{
			if (UserProfileManager.IsAvailable(SPServiceContext.Current))
			{
				UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
				if (userProfile != null)
				{
					FollowedContent followedContent = userProfile.FollowedContent;
					followedContent.Follow(new Uri(web.Url), null);
				}
				else
				{
					ULS.SendTraceTag(1704084u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityUtils.AddSPWebToFollowedContent(): Cannot create UserProfile object for the current user");
				}
			}
			else
			{
				ULS.SendTraceTag(1704085u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityUtils.AddSPWebToFollowedContent(): User Profile Manager is not available");
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1704086u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "CommunityUtils.AddSPWebToFollowedContent(): exception while adding site to followed content: {0}", ex.ToString());
		}
	}

	public static SPListItem EnsureUserInMembersList(EventChangeRecord record, int userID)
	{
		SPListItem sPListItem = GetMembersListItemForUser(record, userID);
		if (sPListItem == null)
		{
			SPFieldUserValue user = record.GetUser(userID.ToString(CultureInfo.InvariantCulture));
			if (user != null && user.User != null)
			{
				sPListItem = EnsureUserInMembersList(record, user.User);
			}
		}
		else if (!IsMemberActive(sPListItem))
		{
			SPFieldUserValue user2 = record.GetUser(userID.ToString(CultureInfo.InvariantCulture));
			if (user2 != null && user2.User != null)
			{
				SetUserStatusInMembersList(record, user2.User, CommunitiesConstants.MemberStatusInt_Active);
			}
		}
		return sPListItem;
	}

	public static SPListItem EnsureUserInMembersList(EventChangeRecord record, SPUser user)
	{
		SPListItem sPListItem = GetMembersListItemForUser(record, user);
		if (sPListItem == null)
		{
			ULS.SendTraceTag(791836u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityUtils.EnsureUserInMembersList(): User does not exist in members list");
			if (DoesUserHavePermissionsToBecomeMember(record.Web, user, bRedirect: true))
			{
				sPListItem = AddUserToMembersList(record, user);
			}
		}
		else if (!IsMemberActive(sPListItem))
		{
			SetUserStatusInMembersList(record, user, CommunitiesConstants.MemberStatusInt_Active);
		}
		return sPListItem;
	}

	public static void UpdateMemberCountInWebPropertyBag(EventChangeRecord record, int change = 0)
	{
		SPWeb web = record.Web;
		bool flag = false;
		if (change != 0)
		{
			int result = 0;
			if (int.TryParse(web.AllProperties["Community_MembersCount"] as string, out result))
			{
				web.AllProperties["Community_MembersCount"] = checked(result + change).ToString(CultureInfo.InvariantCulture);
				flag = true;
			}
			else
			{
				ULS.SendTraceTag(4540228u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityUtils.UpdateMemberCountInWebPropertyBag(): Invalid value in the property bag for member count");
			}
		}
		else
		{
			SPList list = record.GetList("members", () => FunctionalityEnablers.GetCommunityList(record.Web, FunctionalityEnablers.CommunityListType.MembersList));
			if (list != null)
			{
				SPQuery sPQuery = new SPQuery();
				sPQuery.ViewFields = "<FieldRef Name=\"ID\" />";
				sPQuery.ViewFieldsOnly = true;
				sPQuery.Query = "<Where><Eq><FieldRef Name='" + CommunitiesConstants.StatusIntFieldName + "'/><Value Type='Integer'>" + CommunitiesConstants.MemberStatusInt_Active + "</Value></Eq></Where>";
				SPListItemCollection items = list.GetItems(sPQuery);
				if (items != null)
				{
					ULS.SendTraceTag(4540229u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityUtils.UpdateMemberCountInWebPropertyBag(): Updating member count in the web property bag");
					web.AllProperties["Community_MembersCount"] = items.Count.ToString(CultureInfo.InvariantCulture);
					flag = true;
				}
				else
				{
					ULS.SendTraceTag(4540230u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityUtils.UpdateMemberCountInWebPropertyBag(): Cannot fetch member items in the members list");
				}
			}
			else
			{
				ULS.SendTraceTag(4540232u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityUtils.UpdateMemberCountInWebPropertyBag(): Cannot find members list");
			}
		}
		if (flag)
		{
			web.AllowUnsafeUpdates = true;
			web.Update();
		}
	}

	public static bool IsMemberActive(SPListItem listItem)
	{
		return (int)listItem[CommunitiesConstants.StatusIntFieldName] == CommunitiesConstants.MemberStatusInt_Active;
	}

	public static SPListItem GetMembersListItemForUser(EventChangeRecord record, SPUser user)
	{
		SPListItem result = null;
		if (user != null)
		{
			result = GetMembersListItemForUser(record, user.ID);
		}
		return result;
	}

	public static SPListItem GetMembersListItemForUser(EventChangeRecord record, int userID)
	{
		SPListItem item = null;
		SPList list = record.GetList("members", () => FunctionalityEnablers.GetCommunityList(record.Web, FunctionalityEnablers.CommunityListType.MembersList));
		SPQuery sPQuery = new SPQuery();
		sPQuery.RowLimit = 1u;
		sPQuery.Query = "<Where><Eq><FieldRef Name='" + CommunitiesConstants.MemberFieldName + "' LookupId='TRUE'/><Value Type='Lookup'>" + userID + "</Value></Eq></Where>";
		SPListItemCollection items = list.GetItems(sPQuery);
		if (items.Count > 1)
		{
			throw new SPException();
		}
		if (items.Count == 1)
		{
			item = items[0];
			if (item != null)
			{
				item = record.GetListItem(list, item.ID, () => item);
			}
		}
		return item;
	}

	public static bool DoesUserHavePermissionsToBecomeMember(SPWeb web, SPUser user, bool bRedirect = false)
	{
		bool flag = false;
		SPBasePermissions permissionMask = SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems;
		if (user != null)
		{
			if (web.CurrentUser.UserToken.CompareUser(user.UserToken))
			{
				if (web.DoesUserHavePermissions(permissionMask))
				{
					flag = true;
				}
			}
			else if (web.DoesUserHavePermissions(user.LoginName, permissionMask))
			{
				flag = true;
			}
		}
		if (!flag && bRedirect)
		{
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException(StringResourceManager.GetString(LocStringId.Communities_Member_AccessDenied)));
		}
		return flag;
	}

	private static SPListItem AddUserToMembersList(EventChangeRecord record, SPUser user)
	{
		SPListItem sPListItem = null;
		SPList list = record.GetList("members", () => FunctionalityEnablers.GetCommunityList(record.Web, FunctionalityEnablers.CommunityListType.MembersList));
		ULS.SendTraceTag(791837u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityUtils.AddUserToMembersList(): Adding user to members list");
		if (list != null)
		{
			SPListItem membersListItemForUser = GetMembersListItemForUser(record, user);
			if (membersListItemForUser == null)
			{
				SPList communityList = FunctionalityEnablers.GetCommunityList(record.Web, FunctionalityEnablers.CommunityListType.MembersList);
				sPListItem = ElevatedPrivilegesHelper.AddElevatedItem(communityList);
				SPContentTypeId sPContentTypeId = communityList.ContentTypes.BestMatch(new SPContentTypeId(CommunitiesConstants.CommunityMember_ContentTypeId));
				sPListItem[SPBuiltInFieldId.ContentTypeId] = sPContentTypeId;
				sPListItem[SPBuiltInFieldId.Title] = user.Name;
				sPListItem[CommunitiesConstants.MemberFieldName] = user;
				sPListItem[CommunitiesConstants.StatusIntFieldName] = CommunitiesConstants.MemberStatusInt_Active;
				sPListItem.SystemUpdate();
				UpdateMemberCountInWebPropertyBag(record);
			}
		}
		else
		{
			ULS.SendTraceTag(791838u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityUtils.AddUserToMembersList(): members list does not exist");
		}
		return sPListItem;
	}

	private static void SetUserStatusInMembersList(EventChangeRecord record, SPUser user, int status)
	{
		ULS.SendTraceTag(895107u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityUtils.SetUserStatusInMembersList(): setting user status in members list to {0}", status);
		SPWeb web = record.Web;
		web.AllowUnsafeUpdates = true;
		SPListItem membersListItemForUser = GetMembersListItemForUser(record, user.ID);
		if (membersListItemForUser != null)
		{
			membersListItemForUser[CommunitiesConstants.StatusIntFieldName] = status;
			membersListItemForUser[CommunitiesConstants.CommunityMembership_ReputationScore_FieldId] = GetReputationScoreForStatusChange(status, BaseCommunityEventHandler.ParseAsInt(membersListItemForUser[CommunitiesConstants.CommunityMembership_ReputationScore_FieldId]));
			record.AddDirtyItem(membersListItemForUser);
			UpdateMemberCountInWebPropertyBag(record, (status == CommunitiesConstants.MemberStatusInt_Active) ? 1 : (-1));
		}
	}

	internal static int GetReputationScoreForStatusChange(int status, int currentScore)
	{
		checked
		{
			if (status == CommunitiesConstants.MemberStatusInt_Active)
			{
				return Math.Max(0, Math.Abs(currentScore) - 1);
			}
			return -1 * Math.Abs(currentScore) - 1;
		}
	}

	public static void MarkUserAsInactiveInMembersList(SPWeb web, SPUser user)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(web.Site.ID);
			using SPWeb web2 = sPSite.OpenWeb(web.ID);
			EventChangeRecord eventChangeRecord = new EventChangeRecord(web2);
			SetUserStatusInMembersList(eventChangeRecord, user, CommunitiesConstants.MemberStatusInt_Inactive);
			eventChangeRecord.UpdateDirtyItems();
			UpdateMemberCountInWebPropertyBag(eventChangeRecord);
		});
	}

	public static void SetWebPartVisibility(bool hideWebPart, WebPart webPart)
	{
		if (hideWebPart)
		{
			if (webPart.IsStandalone)
			{
				webPart.Visible = false;
			}
			else
			{
				webPart.Hidden = true;
			}
		}
		else
		{
			webPart.Visible = true;
			webPart.Hidden = false;
		}
	}

	public static SPView GetViewByBaseViewID(SPList list, string baseViewID)
	{
		SPView result = null;
		foreach (SPView view in list.Views)
		{
			if (view.BaseViewID == baseViewID)
			{
				result = view;
				break;
			}
		}
		return result;
	}

	public static void EnsureCommunityAccessRequestsEventReceiver(SPWeb web)
	{
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "PageSecurityValidationFailed"));
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(web.Site.ID);
			using SPWeb sPWeb = sPSite.OpenWeb(web.ID);
			SPWeb firstUniqueAncestorWeb = sPWeb.FirstUniqueAncestorWeb;
			SPList arl = null;
			if (SPAccessRequestsUtility.TryGetAccessRequestList(firstUniqueAncestorWeb, out arl))
			{
				if (arl != null && !HasCommunityAccessRequestsEventReceiver(arl))
				{
					AddEventReceiver(arl, SPEventReceiverType.ItemUpdated);
				}
			}
			else
			{
				ULS.SendTraceTag(791839u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "Access Requests list does not exist for web: {0} with the first unique ancestor web: {1}", web.Url, firstUniqueAncestorWeb.Url);
			}
		});
	}

	private static bool HasCommunityAccessRequestsEventReceiver(SPList list)
	{
		bool result = false;
		SPEventReceiverDefinitionCollection eventReceivers = list.EventReceivers;
		for (int i = 0; i < eventReceivers.Count; i = checked(i + 1))
		{
			if (eventReceivers[i].Name == typeof(CommunityAccessRequestsEventReceiver).Name && eventReceivers[i].Type == SPEventReceiverType.ItemUpdated)
			{
				result = true;
			}
		}
		return result;
	}

	private static void AddEventReceiver(SPList list, SPEventReceiverType recType)
	{
		ULS.SendTraceTag(791840u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "Adding event receiver to the Access Requests list: {0}", list.DefaultViewUrl);
		list.ParentWeb.AllowUnsafeUpdates = true;
		SPEventReceiverDefinitionCollection eventReceivers = list.EventReceivers;
		SPEventReceiverDefinition sPEventReceiverDefinition = eventReceivers.Add();
		sPEventReceiverDefinition.Name = typeof(CommunityAccessRequestsEventReceiver).Name;
		sPEventReceiverDefinition.Synchronization = SPEventReceiverSynchronization.Asynchronous;
		sPEventReceiverDefinition.Type = recType;
		sPEventReceiverDefinition.SequenceNumber = 2001;
		sPEventReceiverDefinition.Assembly = typeof(CommunityAccessRequestsEventReceiver).Assembly.ToString();
		sPEventReceiverDefinition.Class = typeof(CommunityAccessRequestsEventReceiver).ToString();
		sPEventReceiverDefinition.Update();
		list.ParentWeb.AllowUnsafeUpdates = false;
	}

	public static bool IsAutoApprovalEnabled(SPWeb web)
	{
		bool result = false;
		if (web.IsRootWeb && web.AllProperties[CommunitiesConstants.CommunityEnableAutoApprovalKey] != null && !bool.TryParse(web.AllProperties[CommunitiesConstants.CommunityEnableAutoApprovalKey].ToString(), out result))
		{
			ULS.SendTraceTag(791841u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityUtils.IsAutoApprovalEnabled(): Invalid value stored for auto approval property on the SPWeb");
		}
		return result;
	}

	public static bool IsAnonymousAccess()
	{
		IPrincipal currentPrincipal = Thread.CurrentPrincipal;
		if (currentPrincipal != null && currentPrincipal.Identity != null && currentPrincipal.Identity.IsAuthenticated)
		{
			return false;
		}
		return true;
	}

	public static bool IsRequestAccessEnabled(SPWeb web)
	{
		bool result = false;
		if (!IsAnonymousAccess())
		{
			SPOutboundMailServiceInstance outboundMailServiceInstance = web.Site.WebApplication.OutboundMailServiceInstance;
			if (outboundMailServiceInstance != null && !string.IsNullOrEmpty(outboundMailServiceInstance.Server.Address) && !SPFarm.Local.Services.GetValue<SPWebService>().CreateActiveDirectoryAccounts && web.RequestAccessEnabled)
			{
				result = true;
			}
		}
		return result;
	}

	public static void HandleAutoApprovalRequest(SPWeb web, SPUser requestedUser)
	{
		ULS.SendTraceTag(791842u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityUtils.HandleAutoApprovalRequest(): Start auto approval request");
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "PageSecurityValidationFailed"));
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(web.Site.ID);
			using SPWeb sPWeb = sPSite.OpenWeb(web.ID);
			EventChangeRecord eventChangeRecord = new EventChangeRecord(sPWeb);
			sPWeb.AllowUnsafeUpdates = true;
			ULS.SendTraceTag(791843u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityUtils.HandleAutoApprovalRequest(): Making sure that default member group exists");
			CreateDefaultAssociatedGroups(sPWeb);
			SPGroup associatedMemberGroup = sPWeb.AssociatedMemberGroup;
			if (associatedMemberGroup != null)
			{
				ULS.SendTraceTag(791872u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityUtils.HandleAutoApprovalRequest(): Adding user to group");
				associatedMemberGroup.AddUser(requestedUser);
			}
			EnsureUserInMembersList(eventChangeRecord, requestedUser);
			eventChangeRecord.UpdateDirtyItems();
			sPWeb.AllowUnsafeUpdates = false;
		});
	}

	public static int GetAccessRequestStatusForCurrentUser(SPWeb web)
	{
		int result = -1;
		SPListItem item = null;
		int currentUserId = ((web.CurrentUser != null) ? web.CurrentUser.ID : (-1));
		SPWeb webWithAccessRequestsList = web.FirstUniqueAncestorWeb;
		if (currentUserId != -1)
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(webWithAccessRequestsList.Site.ID);
				using SPWeb accReqListWebAsSystem = sPSite.OpenWeb(webWithAccessRequestsList.ID);
				if (SPAccessRequestsUtility.TryGetExistingAccessRequest(accReqListWebAsSystem, web, null, null, currentUserId, currentUserId, null, isInvitation: false, out item))
				{
					if (item != null)
					{
						result = (int)item[CommunitiesConstants.AccessRequestsListStatusFieldId];
					}
					else
					{
						ULS.SendTraceTag(791873u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityUtils.GetAccessRequestStatusForCurrentUser(): Access request does not exist for the user");
					}
				}
			});
		}
		return result;
	}

	public static string GetLayoutsPageUrl(SPWeb web, string pageName)
	{
		string text = web.ServerRelativeUrl;
		if (!text.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			text += "/";
		}
		return text + SPUtility.GetLayoutsFolder(web) + "/" + pageName;
	}

	public static SPView GetAbuseReportsView(SPList list)
	{
		SPView result = null;
		if (list.ParentWeb.AllProperties[CommunitiesConstants.CommunityAbuseReportsViewGuid] != null)
		{
			if (!Guid.TryParse(list.ParentWeb.AllProperties[CommunitiesConstants.CommunityAbuseReportsViewGuid].ToString(), out var result2))
			{
				ULS.SendTraceTag(895108u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityUtils.GetAbuseReportsView(): Invalid value stored for view guid property on the SPWeb");
			}
			else
			{
				foreach (SPView view in list.Views)
				{
					if (view.ID == result2)
					{
						result = view;
						break;
					}
				}
			}
		}
		return result;
	}

	public static string GetMonitorReportedContentUrl(SPWeb web)
	{
		SPView abuseReportsView = GetAbuseReportsView(FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.DiscussionsList));
		string result = string.Empty;
		if (abuseReportsView != null)
		{
			result = abuseReportsView.ServerRelativeUrl;
			string text = result;
			result = text + "?" + CommunitiesConstants.ShowModerationTabQueryString + "=" + CommunitiesConstants.ShowModerationTabQueryStringValue;
		}
		else
		{
			ULS.SendTraceTag(2127563u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "Abuse reports view does not exist in the web: {0}", web.Url);
		}
		return result;
	}

	public static SPView GetViewFromListPropertiesByGuid(SPList list, string propertyKey)
	{
		SPView result = null;
		object obj = list.RootFolder.Properties[propertyKey];
		if (obj != null && Guid.TryParse(obj.ToString(), out var result2))
		{
			result = list.Views[result2];
		}
		else
		{
			ULS.SendTraceTag(1914914u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityUtils.GetViewFromListPropertiesByGuid: Unable to retrieve specified view from list");
		}
		return result;
	}

	public static bool HasModeratorRights()
	{
		SPWeb web = SPContext.Current.Web;
		bool result = false;
		if (web != null)
		{
			result = web.DoesUserHavePermissions(SPBasePermissions.CancelCheckout);
		}
		return result;
	}

	public static bool IsReportAbuseEnabled(SPWeb web)
	{
		bool result = false;
		if (web.AllProperties[CommunitiesConstants.CommunityEnableReportAbuseKey] != null && !bool.TryParse(web.AllProperties[CommunitiesConstants.CommunityEnableReportAbuseKey].ToString(), out result))
		{
			ULS.SendTraceTag(895109u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityUtils.IsReportAbuseEnabled(): Invalid value stored for report abuse property on the SPWeb");
		}
		return result;
	}

	public static bool IsAbuseReportsView(SPContext context)
	{
		bool result = false;
		if (context != null)
		{
			SPViewContext viewContext = context.ViewContext;
			result = viewContext != null && viewContext.View != null && viewContext.View.BaseViewID == "6";
		}
		return result;
	}

	public static bool IsCommunitySite(SPWeb web)
	{
		return web.WebTemplate == CommunitiesConstants.CommunityTemplateName;
	}

	public static bool IsCommunityDiscussionList(SPList list)
	{
		bool flag = list != null && list.ParentWeb.Features[CommunitiesConstants.Site_FeatureId] != null;
		if (flag)
		{
			string url = list.RootFolder.Url;
			string communityListRelativePath = FunctionalityEnablers.GetCommunityListRelativePath(list.ParentWeb, FunctionalityEnablers.CommunityListType.DiscussionsList);
			flag = url.StartsWith(communityListRelativePath, ignoreCase: true, list.ParentWeb.UICulture);
		}
		return flag;
	}

	public static bool IsCommunitySiteFeatureActivated(SPWeb web)
	{
		return web.Features[CommunitiesConstants.Site_FeatureId] != null;
	}

	public static void SetDateTimeControlSettings(SPContext spContext, DateTimeControl ctrl)
	{
		if (ctrl != null && spContext != null)
		{
			checked
			{
				ctrl.LocaleId = (int)spContext.RegionalSettings.LocaleId;
				ctrl.TimeZoneID = spContext.RegionalSettings.TimeZone.ID;
				ctrl.HijriAdjustment = spContext.RegionalSettings.AdjustHijriDays;
				ctrl.FirstDayOfWeek = (int)spContext.RegionalSettings.FirstDayOfWeek;
				ctrl.FirstWeekOfYear = spContext.RegionalSettings.FirstWeekOfYear;
				ctrl.ShowWeekNumber = spContext.RegionalSettings.ShowWeeks;
			}
			ctrl.Calendar = (SPCalendarType)spContext.RegionalSettings.CalendarType;
		}
	}

	public static void UpdateWebIndexedPropertyBag(SPWeb elevatedWeb, SPList discussionsList, bool replyAdded = false)
	{
		elevatedWeb.AllowUnsafeUpdates = true;
		bool flag = false;
		if (discussionsList != null)
		{
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.WexLegacyCommunityTimeUpdate))
			{
				DateTime timeLastModified = discussionsList.RootFolder.TimeLastModified;
				elevatedWeb.AllProperties["Community_LastUpdated"] = DateTime.SpecifyKind(timeLastModified, DateTimeKind.Utc).ToString(CultureInfo.InvariantCulture);
				if (!elevatedWeb.IndexedPropertyKeys.Contains("Community_LastUpdated"))
				{
					elevatedWeb.IndexedPropertyKeys.Add("Community_LastUpdated");
				}
			}
			else
			{
				int itemCount = discussionsList.RootFolder.ItemCount;
				int num = checked(discussionsList.ItemCount + 1 - itemCount);
				if (replyAdded && num < 50)
				{
					elevatedWeb.AllProperties["Community_RepliesCount"] = num.ToString(CultureInfo.InvariantCulture);
					flag = true;
				}
				else
				{
					elevatedWeb.AllProperties["Community_TopicsCount"] = itemCount.ToString(CultureInfo.InvariantCulture);
					elevatedWeb.AllProperties["Community_RepliesCount"] = num.ToString(CultureInfo.InvariantCulture);
					flag = true;
				}
			}
			flag = true;
		}
		if (flag)
		{
			elevatedWeb.Update();
		}
	}

	public static void UpdateCategoryNameAndUrlInWebPropertyBag(SPWeb web, SPListItem categoryItem)
	{
		web.AllowUnsafeUpdates = true;
		bool flag = false;
		if (categoryItem != null)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(web.Url);
			stringBuilder.Append(CommunitiesConstants.CommunityCategoryURL);
			stringBuilder.Append(categoryItem.ID.ToString());
			stringBuilder.Append(CommunitiesConstants.CommunityCategorySiteMapQuerryStringParameter);
			stringBuilder.Append(categoryItem.Name);
			if (!web.IndexedPropertyKeys.Contains("Category_Name"))
			{
				web.IndexedPropertyKeys.Add("Category_Name");
				web.IndexedPropertyKeys.Add("Category_URL");
				web.AllProperties["Category_Name"] = categoryItem.Name;
				web.AllProperties["Category_URL"] = stringBuilder.ToString();
				flag = true;
			}
			else if (!web.AllProperties["Category_Name"].ToString().Equals(categoryItem.Name))
			{
				web.AllProperties["Category_Name"] = categoryItem.Name;
				web.AllProperties["Category_URL"] = stringBuilder.ToString();
				flag = true;
			}
		}
		if (flag)
		{
			web.Update();
		}
	}

	public static SPListItem TryGetItem(string listID, int itemID)
	{
		SPListItem result = null;
		if (SPContext.Current != null && SPContext.Current.Web != null && Guid.TryParse(listID, out var result2))
		{
			SPList list = SPContext.Current.Web.Lists.GetList(result2, fetchMetadata: false);
			if (list != null)
			{
				result = list.GetItemById(itemID);
			}
		}
		return result;
	}

	public static void RemoveEventReceiver(SPList list, string receiverClass)
	{
		if (list.EventReceivers == null)
		{
			return;
		}
		for (int i = 0; i < list.EventReceivers.Count; i = checked(i + 1))
		{
			SPEventReceiverDefinition sPEventReceiverDefinition = list.EventReceivers[i];
			if (string.CompareOrdinal(sPEventReceiverDefinition.Class, receiverClass) == 0)
			{
				sPEventReceiverDefinition.Delete();
			}
		}
	}
}
