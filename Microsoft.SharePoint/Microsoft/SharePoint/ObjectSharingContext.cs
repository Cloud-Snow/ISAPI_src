using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Groups;
using Microsoft.SharePoint.Sharing;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

internal class ObjectSharingContext : SharingBase
{
	private enum TabToShow
	{
		SharingDialog,
		GetLinks,
		SharedWith
	}

	private enum SqmShareFileType
	{
		XLSX,
		DOCX,
		PPTX,
		XLS,
		DOC,
		PPT,
		JPG,
		PNG,
		PDF,
		GIF,
		Folder,
		Docset,
		Other
	}

	private enum SqmSharePermissionLevel
	{
		ViewOnly,
		ViewAndEdit,
		FullControl,
		Other
	}

	private delegate void AddRequestOrInviteCallback(SPAccessRequestList targetAccessRequestList, SPUser reqBy, SPList list, SPListItem item);

	private const int MAX_EMAIL_SUBJECT_TEXT = 255;

	private const int MAX_CUSTOM_EMAIL_TEXT = 512;

	private const string INHERITINGSITELINK_FORMAT = "<a href=\"{0}\" target=\"_blank\" title=\"{1}\" id=\"inheritingSiteLink\">{1}</a>";

	private const string DDLGROUPGROUPPREFIX = "group:";

	private const string DDLGROUPROLEPREFIX = "role:";

	private const int MAX_SHARED_USER_DISPLAY = 3;

	private const int MAX_SHARED_USER_COUNT = 10;

	private bool m_useStandardRoles;

	private bool m_useStandardRolesSet;

	private string m_TargetObjectTitle;

	private int m_firstAssociatedGroupId = -1;

	private SPGroupCollection m_referencedGroups;

	private int m_defaultRoleDefinitionId = -1;

	private IEnumerable<SPRoleDefinition> m_referencedRoleDefinitions;

	private bool m_shareByLinkEnabled;

	private bool m_shareByEmailEnabled;

	private bool m_shareByLinkUIEnabled;

	private bool m_bEnableSharingInfoRefactor;

	private SPSharingHelper m_sharingHelper;

	private bool? intendedForSharing;

	private string m_listitemValue;

	internal override SPSecurableObject Securable => base.Securable;

	protected internal override SPBasePermissions RightsRequired => LayoutsPageBase.DefaultLayoutsRights;

	internal ObjectSharingSettings Settings => base.SharingSettings;

	internal bool TabbedDialogEnabled => SPUtility.IsCompatibilityLevel15Up;

	internal bool SharedWithEnabled => Settings.SharePointSettings.SharedWithEnabled;

	internal string PageToRedirectOnCancel
	{
		get
		{
			string urlToDecode = (AccessRequestMode ? GetMyPermissionsPageUrl() : GetUsersPage("user.aspx"));
			return SPHttpUtility.UrlPathDecode(urlToDecode, allowHashParameter: true);
		}
	}

	private SPAuditItemType AuditEventType
	{
		get
		{
			return SPSharingHelper.AuditEventType;
		}
		set
		{
			SPSharingHelper.AuditEventType = value;
		}
	}

	private int GroupId => base.SharingInputs.GroupId;

	internal bool HasStandardRoles
	{
		get
		{
			bool result = false;
			if (IntendedForSharing && !AccessRequestMode && (base.UIMode == AclUIMode.DOCUMENT || base.UIMode == AclUIMode.DOCLIBFOLDER || (base.UIMode == AclUIMode.DOCLIB && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ExternalSharingOfDocLibRoot))) && SPUtility.IsCompatibilityLevel15Up)
			{
				result = StandardRoles.HasStandardRoles;
			}
			return result;
		}
	}

	internal bool IsSimpleSiteSharing
	{
		get
		{
			if (SPUtility.IsSimplifiedSiteSharingEnabled() && m_bEnableSharingInfoRefactor && IntendedForSharing && base.UIMode == AclUIMode.WEB && TargetSecurable.DoesUserHavePermissions(SPBasePermissions.EnumeratePermissions) && ReferencedGroups.Count != 0 && SPUtility.IsCompatibilityLevel15Up)
			{
				return SPSharingHelper.HasDefaultGroups;
			}
			return false;
		}
	}

	internal bool GroupsAvailable { get; set; }

	internal bool AddToGroup
	{
		get
		{
			if (GroupsAvailable)
			{
				return base.UIMode == AclUIMode.WEB;
			}
			return false;
		}
	}

	private SPSharingHelper SPSharingHelper
	{
		get
		{
			if (m_sharingHelper == null)
			{
				m_sharingHelper = new SPSharingHelper(base.UIMode, Securable, base.Web, additivePermission: true, GroupId);
			}
			return m_sharingHelper;
		}
	}

	private bool MembersCanShareMode => SPSharingHelper.MembersCanShareMode;

	internal bool AccessRequestMode
	{
		get
		{
			SPListItem sPListItem = Securable as SPListItem;
			SPList sPList = Securable as SPList;
			if (SPUtility.IsCompatibilityLevel15Up && !MembersCanShareMode && TargetWeb.Site.WebApplication.RequestAccessEnabled && TargetWeb.RequestAccessEnabled && !AddToGroupMode && !CanGrantPermission)
			{
				if (base.UIMode != AclUIMode.WEB && ((base.UIMode != AclUIMode.LISTITEM && base.UIMode != AclUIMode.DOCUMENT && base.UIMode != AclUIMode.FOLDER && base.UIMode != AclUIMode.DOCLIBFOLDER) || sPListItem == null || !sPListItem.ParentList.RequestAccessEnabled))
				{
					if ((base.UIMode == AclUIMode.LIST || base.UIMode == AclUIMode.DOCLIB) && sPList != null)
					{
						return sPList.RequestAccessEnabled;
					}
					return false;
				}
				return true;
			}
			return false;
		}
	}

	private bool AddToGroupMode => base.SharingInputs.AddToGroupMode;

	private bool ShouldHideGroups
	{
		get
		{
			if (!MembersCanShareMode && !AccessRequestMode)
			{
				if (CanAssignUniquePermissions)
				{
					return base.UIMode != AclUIMode.WEB;
				}
				return false;
			}
			return true;
		}
	}

	private bool CanAssignUniquePermissions => SPSharingHelper.CanAssignUniquePermissions;

	private bool UseStandardRoles
	{
		get
		{
			if (!m_useStandardRolesSet)
			{
				if (SPUtility.IsCompatibilityLevel15Up)
				{
					SPList list = null;
					SPListItem item = null;
					InitListAndItemInListOrDocLib(out list, out item);
					m_useStandardRoles = list != null && IntendedForSharing && (HasStandardRoles || (SPDocumentSharingManager.IsDocumentSharingEnabled(list) && StandardRoles.Editor != null && StandardRoles.Reader != null));
				}
				m_useStandardRolesSet = true;
			}
			return m_useStandardRoles;
		}
	}

	private bool IntendedForSharing
	{
		get
		{
			if (!intendedForSharing.HasValue)
			{
				if (base.SharingInputs.UseSimplifiedRoles)
				{
					if (AddToGroupMode)
					{
						ULS.SendTraceTag(7115201u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Should not send GroupId and forSharing in the same request.  ForSharing will be ignored.");
						intendedForSharing = false;
					}
					else
					{
						intendedForSharing = true;
					}
				}
				else
				{
					intendedForSharing = false;
				}
			}
			return intendedForSharing.Value;
		}
	}

	private SPStandardRoleInformation StandardRoles => SPSharingHelper.StandardRoles;

	private bool ShareByEmailEnabled => m_shareByEmailEnabled;

	private bool ShareByLinkEnabled => m_shareByLinkEnabled;

	internal bool ShareByLinkUIEnabled => m_shareByLinkUIEnabled;

	private SPSecurableObject TargetSecurable => SPSharingHelper.TargetSecurable;

	internal string TargetObjectTitle
	{
		get
		{
			if (m_TargetObjectTitle == null)
			{
				if (AddToGroupMode)
				{
					m_TargetObjectTitle = base.Web.Title;
				}
				else
				{
					m_TargetObjectTitle = m_cba.StrName;
				}
			}
			return m_TargetObjectTitle;
		}
	}

	private SPWeb TargetWeb => SPSharingHelper.TargetWeb;

	private SPSecurableObject FirstUniqueSecurableIfDistinctFromSecurable => SPSharingHelper.FirstUniqueSecurableIfDistinctFromSecurable;

	private SPGroupCollection ReferencedGroups
	{
		get
		{
			if (m_referencedGroups == null)
			{
				if (ShouldHideGroups)
				{
					m_referencedGroups = TargetWeb.SiteGroups.GetCollection(new int[0]);
				}
				else
				{
					List<int> associatedGroups = AccessRequestsHelper.GetAssociatedGroups(TargetWeb);
					if (GroupId != 0)
					{
						List<int> list = associatedGroups;
						list.Add(GroupId);
						m_referencedGroups = TargetWeb.SiteGroups.GetCollection(list.ToArray());
					}
					else
					{
						m_referencedGroups = TargetWeb.RoleAssignments.Groups;
					}
					Dictionary<int, bool> referencedGroupsDictionary = SPMembersCanShareUtility.GetReferencedGroupsDictionary(ReferencedGroups);
					bool flag = false;
					if (SPUtility.IsCompatibilityLevel15Up)
					{
						flag = TryGetFirstAssociatedGroupId(referencedGroupsDictionary, out m_firstAssociatedGroupId);
					}
					if (!flag)
					{
						foreach (int item in associatedGroups)
						{
							if (referencedGroupsDictionary.ContainsKey(item))
							{
								m_firstAssociatedGroupId = item;
								break;
							}
						}
					}
				}
			}
			return m_referencedGroups;
		}
	}

	private IEnumerable<SPRoleDefinition> ReferencedRoleDefinitions
	{
		get
		{
			EnsureReferencedRoleDefinitions();
			return m_referencedRoleDefinitions;
		}
	}

	private int DefaultRoleDefinitionId
	{
		get
		{
			EnsureReferencedRoleDefinitions();
			return m_defaultRoleDefinitionId;
		}
	}

	private string SelectedItemValue
	{
		get
		{
			return m_listitemValue;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				m_listitemValue = Settings.SharePointSettings.SelectedGroup;
			}
			else
			{
				m_listitemValue = value;
			}
		}
	}

	internal bool CanGrantPermission => SPSharingHelper.CanGrantPermission;

	protected internal bool CanSendLink
	{
		get
		{
			bool result = false;
			try
			{
				result = ShareByLinkUIEnabled && ShareByLinkEnabled && m_cba.CanManageSharingLink && Securable.DoesUserHavePermissions(SPBasePermissions.ManagePermissions) && !m_cba.IrmEnabled;
			}
			catch (ArgumentException)
			{
			}
			return result;
		}
	}

	protected internal bool CanCreateOrDestroyLink
	{
		get
		{
			if (ShareByLinkEnabled && (Securable.DoesUserHavePermissions(SPBasePermissions.ManagePermissions) || MembersCanShareMode))
			{
				return !m_cba.IrmEnabled;
			}
			return false;
		}
	}

	protected internal bool CanPickerAcceptAnyEmail
	{
		get
		{
			if (Securable.DoesUserHavePermissions(SPBasePermissions.ManagePermissions) || MembersCanShareMode)
			{
				if (!ShareByEmailEnabled)
				{
					if (ShareByLinkUIEnabled)
					{
						return ShareByLinkEnabled;
					}
					return false;
				}
				return true;
			}
			return false;
		}
	}

	internal ObjectSharingContext(SharingInput sharingInput)
		: base(sharingInput)
	{
	}

	internal bool AclPageAccessRequestMode()
	{
		return Settings.AccessRequestMode;
	}

	internal string AclPageAddToGroupModeName()
	{
		return Settings.SharePointSettings.AddToGroupModeName;
	}

	internal string AclPageInheritingWebLink()
	{
		return Settings.InheritingWebLink;
	}

	internal bool AclPagePermissionsOnlyMode()
	{
		return Settings.PermissionsOnlyMode;
	}

	internal string GetPageTitle()
	{
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			if (Settings.SharePointSettings.ShouldShowLockdownSharingPage)
			{
				return SPHttpUtility.HtmlEncode(GetResourceString("aclinv_LockdownMode_PageTitle"));
			}
			string strName = m_cba.StrName;
			if (base.SupportAclPropagation)
			{
				return SPHttpUtility.HtmlEncode(GetResourceString("aclinv_PageTitleFormat_withAclPropagation", strName));
			}
			return SPHttpUtility.HtmlEncode(GetResourceString("aclinv_PageTitleFormat", strName));
		}
		return SPHttpUtility.HtmlEncode(GetResourceString("aclinv_pagetitle"));
	}

	internal string AclPageWebLink()
	{
		return SPHttpUtility.NoEncode(m_cba.StrWebUrl);
	}

	internal string AclPageItemName()
	{
		return SPHttpUtility.NoEncode(m_cba.StrName);
	}

	internal string AclPageItemID()
	{
		if (base.UIMode == AclUIMode.DOCUMENT || base.UIMode == AclUIMode.DOCLIBFOLDER || base.UIMode == AclUIMode.LISTITEM || base.UIMode == AclUIMode.FOLDER)
		{
			return SPHttpUtility.UrlPathEncode(((ItemAcl)m_cba).StrItemID, allowHashParameter: false);
		}
		return string.Empty;
	}

	internal string AclPageListID()
	{
		string result = "";
		if (m_list != null)
		{
			if (m_cba is ListAcl listAcl)
			{
				result = SPHttpUtility.UrlPathEncode(listAcl.StrListID, allowHashParameter: false);
			}
			else if (m_cba is ItemAcl itemAcl)
			{
				result = SPHttpUtility.UrlPathEncode(itemAcl.StrListID, allowHashParameter: false);
			}
		}
		return result;
	}

	internal bool AclPageCanManageLink()
	{
		return SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(MembersCanShareMode, () => TargetSecurable.DoesUserHavePermissions(SPBasePermissions.ManagePermissions));
	}

	internal string AclPageSharingInformation()
	{
		if (IntendedForSharing)
		{
			return SerializeSharingInfoToJson(GetSharingInformation());
		}
		return string.Empty;
	}

	internal bool IsMobileView()
	{
		if (!string.IsNullOrWhiteSpace(SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "objURL")))
		{
			return true;
		}
		return false;
	}

	private SPObjectSharingInformation GetSharingInformation()
	{
		return SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(MembersCanShareMode, () => SPObjectSharingInformation.GetObjectSharingInformation(TargetSecurable, excludeCurrentUser: true, excludeSiteAdmin: false, excludeSecurityGroups: true, retrieveAnonymousLinks: true, retrieveUserInfoDetails: false, checkForAccessRequests: false, retrievePermissionLevels: false));
	}

	protected internal override void SetupExternalSharingMembers()
	{
		if (m_list != null)
		{
			if (base.UIMode == AclUIMode.DOCUMENT || (base.UIMode == AclUIMode.DOCLIB && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ExternalSharingOfDocLibRoot)) || base.UIMode == AclUIMode.DOCLIBFOLDER)
			{
				SPSite site = m_list.ParentWeb.Site;
				m_shareByLinkEnabled = base.UIMode == AclUIMode.DOCUMENT && site.ShareByLinkEnabled;
				m_shareByLinkUIEnabled = m_shareByLinkEnabled && TabbedDialogEnabled && SPCollaborationTypesHelper.IsShareByLinkUIEnabledOnSiteSubscription(site.SiteSubscription, site);
				m_shareByEmailEnabled = site.ShareByEmailEnabled;
			}
		}
		else if (base.UIMode == AclUIMode.WEB)
		{
			m_shareByLinkEnabled = false;
			m_shareByEmailEnabled = base.Web.Site.ShareByEmailEnabled;
		}
	}

	internal void Initialize()
	{
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			if (!m_bEnableSharingInfoRefactor)
			{
				Settings.SharePointSettings.GroupRoleDefinitionNamesLines = GetGroupRoleDefinitionNamesLines();
				Settings.SharePointSettings.GroupNameLines = GetGroupNameLines();
				Settings.SharePointSettings.RoleDefinitionNameLines = GetRoleDefinitionNameLines();
			}
			return;
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (SPGroup referencedGroup in ReferencedGroups)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(",");
			}
			stringBuilder.Append("\"");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(SPResource.GetString("ACLAddGroupSubject", referencedGroup.Name, base.Web.Title)));
			stringBuilder.Append("\"");
		}
		Settings.SharePointSettings.AddToGroupEmailSubjectLines = stringBuilder.ToString();
		stringBuilder.Clear();
		stringBuilder.AppendFormat("\"{0}\"", SPHttpUtility.EcmaScriptStringLiteralEncode(m_cba.StrMailSubject));
		Settings.SharePointSettings.AddToRoleEmailSubjectLines = stringBuilder.ToString();
	}

	protected internal override void InitPage()
	{
		m_bEnableSharingInfoRefactor = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CSRSharingDialog) && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharingInfoRefactor);
		if (!SPUtility.IsCompatibilityLevel15Up)
		{
			base.PickerSettings.SelectionSet = (AddToGroupMode ? "User,SecGroup" : "User,SecGroup,SPGroup");
			base.PickerSettings.AcceptAnyEmailAddresses = CanPickerAcceptAnyEmail;
		}
		else
		{
			if (MembersCanShareMode)
			{
				ULS.SendTraceTag(7115166u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Aclinv::InitPage(): Sharing dialog - MembersCanShare mode detected.");
				if (base.UIMode == AclUIMode.WEB)
				{
					AuditEventType = SPAuditItemType.Web;
				}
				else
				{
					AuditEventType = SPAuditItemType.Document;
				}
			}
			base.PickerSettings.PrincipalAccountType = (AddToGroupMode ? "User,SecGroup" : "User,SecGroup,SPGroup");
			base.PickerSettings.AllowEmailAddresses = CanPickerAcceptAnyEmail;
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.EmailOnlyClientPeoplePicker))
			{
				base.PickerSettings.AllowOnlyEmailAddresses = SPUtility.IsDutyOfCarePeoplePicker();
			}
		}
		bool isEmailServerSet = SPUtility.IsEmailServerSet(TargetWeb);
		Settings.CanSendEmail = isEmailServerSet;
		if (SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(MembersCanShareMode, () => (base.UIMode == AclUIMode.DOCUMENT || base.UIMode == AclUIMode.DOCLIBFOLDER || (base.UIMode == AclUIMode.DOCLIB && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ExternalSharingOfDocLibRoot))) && !CanGrantPermission && (!isEmailServerSet || (!AccessRequestMode && !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.NoAclsEmailOnlyShareDialog)))))
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "ACLAccessRequestOff"), -2130575137);
		}
		if (!SPUtility.IsCompatibilityLevel15Up)
		{
			InitRoleArea();
		}
		InitDdlGroup();
		if (isEmailServerSet)
		{
			if (SPUtility.IsCompatibilityLevel15Up)
			{
				Settings.SharePointSettings.txtEmailSubjectText = SPResource.GetString(CultureInfo.CurrentCulture, "ACLInviteDefaultSubject", base.Web.CurrentUser.Name, TargetObjectTitle);
				if (SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(MembersCanShareMode, () => CanSendLink))
				{
					Settings.CanSendLink = CanSendLink;
					InitRequireSignInLabel();
				}
				base.PickerSettings.VisibleSuggestions = 5;
			}
			else
			{
				Settings.SharePointSettings.ifsSendEmailVisible = true;
			}
		}
		if (base.UIMode == AclUIMode.DOCLIB && m_list.BaseTemplate == SPListTemplateType.PictureLibrary)
		{
			Settings.IsPictureLibrary = true;
		}
		InitGivePermissionsSection(isEmailServerSet);
		try
		{
			if (base.Web.CurrentUser.IsShareByEmailGuestUser)
			{
				Settings.IsGuestUser = true;
				base.PickerSettings.PrincipalSource = SPPrincipalSource.UserInfoList;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7115167u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, ex.Message);
		}
		Settings.AccessRequestMode = AccessRequestMode;
		if (!MembersCanShareMode && !CanGrantPermission && !Settings.AccessRequestMode && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.NoAclsEmailOnlyShareDialog))
		{
			base.PickerSettings.PrincipalSource = SPPrincipalSource.UserInfoList;
		}
		Settings.WebUrl = AclPageWebLink();
		if (m_list != null)
		{
			Settings.ListId = m_list.ID;
		}
		ComputeUniqueSecurableUrlAndTitle(Securable, out var url, out var _);
		Settings.ItemId = AclPageItemID();
		Settings.ItemName = TargetObjectTitle;
		Settings.ItemUrl = base.Web.GetServerRelativeUrlFromUrl(url);
		Settings.SharePointSettings.SharedWithEnabled = TabbedDialogEnabled && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharedWithSharingDialogTab);
		if (HasStandardRoles)
		{
			Settings.HasEditRole = StandardRoles.Editor != null;
			Settings.HasReadRole = StandardRoles.Reader != null;
		}
		Settings.SupportsAclPropagation = base.SupportAclPropagation;
		Settings.ShowExternalSharingWarning = SPCollaborationTypesHelper.GetShowExternalSharingWarningOnFarm();
		if (base.UIMode == AclUIMode.DOCUMENT && Securable is SPListItem sPListItem)
		{
			UserSharingCapabilities userSharingCapabilities = SPObjectSharingInformation.CanCurrentUserShareDocument(SPUrlUtility.CombineUrl(base.Web.Url, sPListItem.Url), useContext: false);
			Settings.CanCurrentUserShareInternally = (userSharingCapabilities & UserSharingCapabilities.CanShareInternally) == UserSharingCapabilities.CanShareInternally;
			Settings.CanCurrentUserShareExternally = (userSharingCapabilities & UserSharingCapabilities.CanShareExternally) == UserSharingCapabilities.CanShareExternally;
			Settings.CanCurrentUserRetrieveReadonlyLink = (userSharingCapabilities & UserSharingCapabilities.CanUseReadonlyLink) == UserSharingCapabilities.CanUseReadonlyLink;
			Settings.CanCurrentUserManageReadonlyLink = (userSharingCapabilities & UserSharingCapabilities.CanManageReadonlyLink) == UserSharingCapabilities.CanManageReadonlyLink;
			Settings.CanCurrentUserRetrieveReadWriteLink = (userSharingCapabilities & UserSharingCapabilities.CanUseReadWriteLink) == UserSharingCapabilities.CanUseReadWriteLink;
			Settings.CanCurrentUserManageReadWriteLink = (userSharingCapabilities & UserSharingCapabilities.CanManageReadWriteLink) == UserSharingCapabilities.CanManageReadWriteLink;
			Settings.CanCurrentUserRetrieveOrganizationReadonlyLink = (userSharingCapabilities & UserSharingCapabilities.CanUseOrganizationReadonlyLink) == UserSharingCapabilities.CanUseOrganizationReadonlyLink;
			Settings.CanCurrentUserManageOrganizationReadonlyLink = (userSharingCapabilities & UserSharingCapabilities.CanManageOrganizationReadonlyLink) == UserSharingCapabilities.CanManageOrganizationReadonlyLink;
			Settings.CanCurrentUserRetrieveOrganizationReadWriteLink = (userSharingCapabilities & UserSharingCapabilities.CanUseOrganizationReadWriteLink) == UserSharingCapabilities.CanUseOrganizationReadWriteLink;
			Settings.CanCurrentUserManageOrganizationReadWriteLink = (userSharingCapabilities & UserSharingCapabilities.CanManageOrganizationReadWriteLink) == UserSharingCapabilities.CanManageOrganizationReadWriteLink;
		}
		Settings.ObjectSharingInformation = GetSharingInformation();
		Settings.CanShareFolder = Settings.ObjectSharingInformation.CanBeShared;
		Settings.CanSendLink = CanSendLink;
		Settings.PermissionsOnlyMode = AddToGroup || ShouldHideGroups;
		string valueToEncode = null;
		if (FirstUniqueSecurableIfDistinctFromSecurable != null)
		{
			bool allowHashParameter = false;
			ComputeUniqueSecurableUrlAndTitle(FirstUniqueSecurableIfDistinctFromSecurable, out var url2, out var title2);
			valueToEncode = string.Format(CultureInfo.InvariantCulture, "<a href=\"{0}\" target=\"_blank\" title=\"{1}\" id=\"inheritingSiteLink\">{1}</a>", new object[2]
			{
				SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(url2, allowHashParameter)),
				SPHttpUtility.HtmlEncode(title2)
			});
		}
		Settings.InheritingWebLink = SPHttpUtility.NoEncode(valueToEncode);
		Settings.IsUserSiteAdmin = base.Web.CurrentUser.IsSiteAdmin;
		Settings.SharePointSettings.IsMobileView = IsMobileView();
		Settings.SharePointSettings.UserDisplayUrl = base.Web.GetServerRelativeUrlFromUrl(SPUtility.GetLayoutsFolder(base.Web) + "/userdisp.aspx");
		Settings.SharePointSettings.IntendedForSharing = IntendedForSharing;
		Settings.SharePointSettings.SharingCssLink = SPUtility.MakeBrowserCacheSafeLayoutsUrl("styles/aclinv.css", localizable: true);
		List<string> list = new List<string>();
		list.Add(ScriptLink.GetScriptUrl("SP.js", localizable: false));
		list.Add(ScriptLink.GetScriptUrl("SP.Runtime.js", localizable: false));
		list.Add(ScriptLink.GetScriptUrl("clientforms.js", localizable: false));
		list.Add(ScriptLink.GetScriptUrl("clienttemplates.js", localizable: false));
		list.Add(ScriptLink.GetScriptUrl("clientpeoplepicker.js", localizable: false));
		list.Add(ScriptLink.GetScriptUrl("autofill.js", localizable: false));
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AnonymousLinkExpiration))
		{
			list.Add(ScriptLink.GetScriptUrl("SP.Init.js", localizable: false));
		}
		Settings.SharePointSettings.RequiredScriptFileLinks = list;
		Settings.SharePointSettings.AddToGroupModeName = string.Empty;
		if (AddToGroupMode)
		{
			Settings.SharePointSettings.AddToGroupModeName = SPHttpUtility.HtmlEncode(GetAddToGroupModeName());
		}
	}

	internal override SPRoleDefinitionBindingCollection GetRoleBindingsFromSelection()
	{
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			SPRoleDefinitionBindingCollection sPRoleDefinitionBindingCollection = new SPRoleDefinitionBindingCollection();
			SPRoleDefinition roleDefinitionFromSelection = GetRoleDefinitionFromSelection();
			if (roleDefinitionFromSelection != null)
			{
				sPRoleDefinitionBindingCollection.Add(roleDefinitionFromSelection);
			}
			return sPRoleDefinitionBindingCollection;
		}
		return base.GetRoleBindingsFromSelection();
	}

	internal void ProcessOnLoad()
	{
		LoadAndInit();
		base.PageTarget = Securable;
	}

	internal string CreateOrDestroyLink(bool bCreate, bool readWrite)
	{
		return CreateOrDestroyLink(bCreate, readWrite, SPShareByLinkHelper.SharingType.Default, null);
	}

	internal string CreateOrDestroyLink(bool bCreate, bool readWrite, SPShareByLinkHelper.SharingType type)
	{
		return CreateOrDestroyLink(bCreate, readWrite, type, null);
	}

	internal string CreateOrDestroyLink(bool bCreate, bool readWrite, DateTime? expiration)
	{
		return CreateOrDestroyLink(bCreate, readWrite, SPShareByLinkHelper.SharingType.Default, expiration);
	}

	internal string CreateOrDestroyLink(bool bCreate, bool readWrite, SPShareByLinkHelper.SharingType type, DateTime? expiration)
	{
		string link = null;
		try
		{
			SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(MembersCanShareMode, delegate
			{
				if (bCreate)
				{
					ULS.SendTraceTag(7115168u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Aclinv Create link start.");
					if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
					{
						if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AnonymousLinkExpiration))
						{
							link = SPSharingByLinkHelper.EnsureSharingLink(Securable, readWrite, type, expiration);
						}
						else
						{
							link = SPSharingByLinkHelper.EnsureSharingLink(Securable, readWrite, type, null);
						}
					}
					else
					{
						link = SPSharingByLinkHelper.EnsureSharingLink(Securable, readWrite);
					}
					ULS.SendTraceTag(7115169u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Aclinv Create Link Success.");
				}
				else
				{
					ULS.SendTraceTag(7115170u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Aclinv destroy link start.");
					if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
					{
						SPSharingByLinkHelper.DestroySharingLink(Securable, readWrite, type);
					}
					else
					{
						SPSharingByLinkHelper.DestroySharingLink(Securable, readWrite);
					}
					ULS.SendTraceTag(7115171u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Aclinv destroy link success.");
				}
			});
		}
		catch (Exception ex)
		{
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
			{
				Guid guid = Guid.Empty;
				if (Securable is SPListItem sPListItem)
				{
					guid = sPListItem.UniqueId;
				}
				ULS.SendTraceTag(8201741u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ObjectSharingContext::CreateOrDestroyLink - Failed to {0} a sharing link. DocId: {1}, LinkKind: {2}. {3}", bCreate ? "create" : "destroy", guid.ToString(), SPSharingLinksList.DetermineLinkKind(type, readWrite).ToString(), ex);
			}
			if (bCreate)
			{
				base.SharingInputs.Context.Response.Headers.Add("SharePoint-CreateSharingLink-Error", ex.Message);
			}
			else
			{
				base.SharingInputs.Context.Response.Headers.Add("SharePoint-DestroySharingLink-Error", ex.Message);
			}
			ULS.SendTraceTag(7115200u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, ex.Message);
			base.SharingInputs.Context.Response.StatusCode = 500;
			throw;
		}
		return link;
	}

	internal void InitDdlGroup()
	{
		bool flag = false;
		if (HasStandardRoles)
		{
			Settings.SimplifiedRoles.Clear();
			if (StandardRoles.Editor != null)
			{
				Settings.SimplifiedRoles.Add(SPResource.GetString("ACLCanEditSimplifiedRole"), GetItemValue(StandardRoles.Editor.Id, isGroup: false));
			}
			if (StandardRoles.Reader != null)
			{
				Settings.SimplifiedRoles.Add(SPResource.GetString("ACLCanViewSimplifiedRole"), GetItemValue(StandardRoles.Reader.Id, isGroup: false));
			}
		}
		else if (IsSimpleSiteSharing)
		{
			Settings.SimplifiedRoles.Clear();
			if (SPSharingHelper.OwnerGroup != null)
			{
				Settings.SimplifiedRoles.Add(SPResource.GetString("ACLCanAdminDefaultOwnerGroup"), GetItemValue(SPSharingHelper.OwnerGroup.ID, isGroup: true));
			}
			if (SPSharingHelper.MemberGroup != null)
			{
				Settings.SimplifiedRoles.Add(SPResource.GetString("ACLCanEditDefaultMemberGroup"), GetItemValue(SPSharingHelper.MemberGroup.ID, isGroup: true));
			}
			if (SPSharingHelper.VisitorGroup != null)
			{
				Settings.SimplifiedRoles.Add(SPResource.GetString("ACLCanViewDefaultVisitorGroup"), GetItemValue(SPSharingHelper.VisitorGroup.ID, isGroup: true));
			}
			AddGroupsToSharingPermissions();
		}
		else
		{
			flag = true;
			if (m_bEnableSharingInfoRefactor)
			{
				AddGroupsToSharingPermissions();
				if (Settings.PermissionInformationCollection.Count == 0)
				{
					flag = false;
					if (!SPUtility.IsCompatibilityLevel15Up)
					{
						Settings.SharePointSettings.PanelViewGroupPermVisible = false;
					}
				}
			}
			else
			{
				SPRoleAssignmentCollection roleAssignments = null;
				if (TargetSecurable.DoesUserHavePermissions(SPBasePermissions.EnumeratePermissions))
				{
					roleAssignments = TargetSecurable.RoleAssignments;
				}
				foreach (SPGroup referencedGroup in ReferencedGroups)
				{
					if (!referencedGroup.Hidden)
					{
						string groupNameWithRoleDefinitionNames = AccessRequestsHelper.GetGroupNameWithRoleDefinitionNames(referencedGroup, roleAssignments, SPUtility.IsCompatibilityLevel15Up);
						string itemValue = GetItemValue(referencedGroup.ID, isGroup: true);
						Settings.GroupsList.Add(groupNameWithRoleDefinitionNames, itemValue);
						if ((GroupId > 0) ? (referencedGroup.ID == GroupId) : (referencedGroup.ID == m_firstAssociatedGroupId))
						{
							Settings.SharePointSettings.SelectedGroup = itemValue;
						}
					}
				}
				if (Settings.GroupsList.Count == 0)
				{
					flag = false;
					if (!SPUtility.IsCompatibilityLevel15Up)
					{
						Settings.SharePointSettings.PanelViewGroupPermVisible = false;
					}
				}
			}
			if (SPUtility.IsCompatibilityLevel15Up && (!flag || base.UIMode != AclUIMode.WEB || !IntendedForSharing))
			{
				AddRolesToDdlGroup(flag);
			}
			if (!m_bEnableSharingInfoRefactor && Settings.GroupsList.Count == 0)
			{
				Settings.GroupsList.Add(SPResource.GetString("DropDownListNoneValue"), string.Empty);
			}
		}
		GroupsAvailable = flag;
	}

	private void AddRolesToDdlGroup(bool groupsAvailable)
	{
		IEnumerable<SPRoleDefinition> referencedRoleDefinitions = ReferencedRoleDefinitions;
		int defaultRoleDefinitionId = DefaultRoleDefinitionId;
		foreach (SPRoleDefinition item in referencedRoleDefinitions)
		{
			string text = SPEncode.HtmlEncode(item.Name);
			string itemValue = GetItemValue(item.Id, isGroup: false);
			if (m_bEnableSharingInfoRefactor)
			{
				string description = string.Format(CultureInfo.InvariantCulture, "<span class=\"ms-tooltip\" title=\"{0}\">{1}</span>", new object[2]
				{
					SPHttpUtility.HtmlEncode(item.Description),
					SPHttpUtility.HtmlEncode(item.Name)
				});
				Settings.PermissionInformationCollection.Add(new SharingPermissionInformation(SharingPermissionKind.Role, text, itemValue, description));
			}
			else
			{
				Settings.GroupsList.Add(text, itemValue);
			}
			if (!groupsAvailable && item.Id == defaultRoleDefinitionId)
			{
				Settings.SharePointSettings.SelectedGroup = itemValue;
			}
		}
	}

	private string GetItemValue(int itemId, bool isGroup)
	{
		if (!SPUtility.IsCompatibilityLevel15Up)
		{
			return itemId.ToString(CultureInfo.InvariantCulture);
		}
		if (!isGroup)
		{
			return "role:" + itemId.ToString(CultureInfo.InvariantCulture);
		}
		return "group:" + itemId.ToString(CultureInfo.InvariantCulture);
	}

	private void InitGivePermissionsSection(bool isEmailServerSet)
	{
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			if (MembersCanShareMode || AccessRequestMode || (!AccessRequestMode && !CanGrantPermission) || AddToGroupMode || HasStandardRoles)
			{
				Settings.SharePointSettings.PanelGivePermissionsVisible = false;
				if (!isEmailServerSet)
				{
					Settings.SharePointSettings.PanelShowHideMoreOptionsVisible = false;
				}
			}
			if (AddToGroupMode)
			{
				string addToGroupModeName = GetAddToGroupModeName();
				Settings.SharePointSettings.Label_Aclinv_PageDescText = SPHttpUtility.HtmlEncode(GetResourceString("people_addusertogroup_pagetitle", addToGroupModeName));
			}
			if (HasStandardRoles || IsSimpleSiteSharing)
			{
				Settings.SharePointSettings.PanelSimplifiedRoleSelectorVisible = true;
				Settings.SharePointSettings.PanelGivePermissionsVisible = false;
			}
		}
		else if (GroupId != 0)
		{
			Settings.SharePointSettings.IfsGivePermissionsVisible = false;
			SPGroup byID = ReferencedGroups.GetByID(GroupId);
			string text = string.Empty;
			if (byID != null)
			{
				text = byID.Name;
			}
			Settings.SharePointSettings.Label_Aclinv_PageDescText = SPHttpUtility.HtmlEncode(GetResourceString("people_addusertogroup_pagetitle", text));
			Settings.SharePointSettings.txtEmailSubjectText = SPHttpUtility.HtmlEncode(GetResourceString("ACLAddGroupSubject", byID.Name, base.Web.Title));
		}
	}

	private void InitRequireSignInLabel()
	{
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			string resourceString = GetResourceString("aclinv_RequireSignIn_Checkbox");
			string resourceString2 = GetResourceString("aclinv_RequireSignIn_TooltipDescription");
			string chkRequireSignInText = string.Format(CultureInfo.InvariantCulture, "<span class=\"ms-tooltip\" title=\"{0}\">{1}</span>", new object[2]
			{
				SPHttpUtility.HtmlEncode(resourceString2),
				SPHttpUtility.HtmlEncode(resourceString)
			});
			Settings.SharePointSettings.chkRequireSignInText = chkRequireSignInText;
		}
	}

	private void InitRoleArea()
	{
		if (!CanGrantPermission)
		{
			return;
		}
		foreach (SPRoleDefinition roleDefinition in base.Web.RoleDefinitions)
		{
			if (roleDefinition.Type == SPRoleType.Guest)
			{
				continue;
			}
			string text = SPEncode.HtmlEncode(roleDefinition.Name);
			string text2 = SPUtility.AutoHyperLinking(base.Web, roleDefinition.Description);
			if (m_bEnableSharingInfoRefactor)
			{
				if (!string.IsNullOrEmpty(text2))
				{
					string.Format(CultureInfo.InvariantCulture, SPResource.GetString("SharingPermissionNameFormat"), new object[2] { text, text2 });
				}
				text2 = string.Format(CultureInfo.InvariantCulture, "<span class=\"ms-tooltip\" title=\"{0}\">{1}</span>", new object[2]
				{
					SPHttpUtility.HtmlEncode(roleDefinition.Description),
					SPHttpUtility.HtmlEncode(roleDefinition.Name)
				});
				Settings.PermissionInformationCollection.Add(new SharingPermissionInformation(SharingPermissionKind.Role, text, roleDefinition.Id.ToString(CultureInfo.InvariantCulture), text2));
			}
			else
			{
				if (!string.IsNullOrEmpty(text2))
				{
					text = text + " - " + text2;
				}
				Settings.Roles.Add(text, roleDefinition.Id.ToString(CultureInfo.InvariantCulture));
			}
		}
	}

	private bool IsDefaultGroup(SPGroup group)
	{
		if (group == null)
		{
			ULS.SendTraceTag(7927368u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ObjectSharingContext::InitDdlGroup(): IsDefaultGroup - group is null.");
			return false;
		}
		if ((SPSharingHelper.OwnerGroup == null || group.ID != SPSharingHelper.OwnerGroup.ID) && (SPSharingHelper.MemberGroup == null || group.ID != SPSharingHelper.MemberGroup.ID))
		{
			if (SPSharingHelper.VisitorGroup != null)
			{
				return group.ID == SPSharingHelper.VisitorGroup.ID;
			}
			return false;
		}
		return true;
	}

	private void AddSimplifiedPermissons(SPRoleAssignmentCollection roleAssignments)
	{
		if (ReferencedGroups.Count != 0)
		{
			if (SPSharingHelper.OwnerGroup != null && !SPSharingHelper.OwnerGroup.Hidden && ReferencedGroups.GetByID(SPSharingHelper.OwnerGroup.ID) != null)
			{
				Settings.PermissionInformationCollection.Add(new SharingPermissionInformation(SharingPermissionKind.Group, SPResource.GetString("ACLCanAdminDefaultOwnerGroup"), GetItemValue(SPSharingHelper.OwnerGroup.ID, isGroup: true), AccessRequestsHelper.GetGroupNameWithRoleDefinitionNames(SPSharingHelper.OwnerGroup, roleAssignments, SPUtility.IsCompatibilityLevel15Up), IsDefaultPermission: true));
			}
			if (SPSharingHelper.MemberGroup != null && !SPSharingHelper.MemberGroup.Hidden && ReferencedGroups.GetByID(SPSharingHelper.MemberGroup.ID) != null)
			{
				Settings.PermissionInformationCollection.Add(new SharingPermissionInformation(SharingPermissionKind.Group, SPResource.GetString("ACLCanEditDefaultMemberGroup"), GetItemValue(SPSharingHelper.MemberGroup.ID, isGroup: true), AccessRequestsHelper.GetGroupNameWithRoleDefinitionNames(SPSharingHelper.MemberGroup, roleAssignments, SPUtility.IsCompatibilityLevel15Up), IsDefaultPermission: true));
			}
			if (SPSharingHelper.VisitorGroup != null && !SPSharingHelper.VisitorGroup.Hidden && ReferencedGroups.GetByID(SPSharingHelper.VisitorGroup.ID) != null)
			{
				Settings.PermissionInformationCollection.Add(new SharingPermissionInformation(SharingPermissionKind.Group, SPResource.GetString("ACLCanViewDefaultVisitorGroup"), GetItemValue(SPSharingHelper.VisitorGroup.ID, isGroup: true), AccessRequestsHelper.GetGroupNameWithRoleDefinitionNames(SPSharingHelper.VisitorGroup, roleAssignments, SPUtility.IsCompatibilityLevel15Up), IsDefaultPermission: true));
			}
		}
	}

	private void AddGroupsToSharingPermissions()
	{
		SPRoleAssignmentCollection roleAssignments = null;
		if (TargetSecurable.DoesUserHavePermissions(SPBasePermissions.EnumeratePermissions))
		{
			roleAssignments = TargetSecurable.RoleAssignments;
		}
		if (SPUtility.IsSimplifiedSiteSharingEnabled())
		{
			AddSimplifiedPermissons(roleAssignments);
		}
		foreach (SPGroup referencedGroup in ReferencedGroups)
		{
			if (!referencedGroup.Hidden)
			{
				string itemValue = GetItemValue(referencedGroup.ID, isGroup: true);
				if ((GroupId > 0) ? (referencedGroup.ID == GroupId) : (referencedGroup.ID == m_firstAssociatedGroupId))
				{
					Settings.SharePointSettings.SelectedGroup = itemValue;
				}
				if (!SPUtility.IsSimplifiedSiteSharingEnabled() || !IsDefaultGroup(referencedGroup))
				{
					string groupNameWithRoleDefinitionNames = AccessRequestsHelper.GetGroupNameWithRoleDefinitionNames(referencedGroup, roleAssignments, SPUtility.IsCompatibilityLevel15Up);
					string groupRoleDefinitionNames = AccessRequestsHelper.GetGroupRoleDefinitionNames(referencedGroup, roleAssignments, SPUtility.IsCompatibilityLevel15Up, wrapInDescriptionTooltip: true);
					Settings.PermissionInformationCollection.Add(new SharingPermissionInformation(SharingPermissionKind.Group, groupNameWithRoleDefinitionNames, itemValue, groupRoleDefinitionNames));
				}
			}
		}
	}

	private string[] GetGroupNameLines()
	{
		List<string> list = new List<string>();
		foreach (SPGroup referencedGroup in ReferencedGroups)
		{
			if (!referencedGroup.Hidden)
			{
				list.Add(SPEncode.HtmlEncode(referencedGroup.Name));
			}
		}
		return list.ToArray();
	}

	private string[] GetGroupRoleDefinitionNamesLines()
	{
		SPRoleAssignmentCollection roleAssignments = null;
		if (TargetSecurable.DoesUserHavePermissions(SPBasePermissions.EnumeratePermissions))
		{
			roleAssignments = TargetSecurable.RoleAssignments;
		}
		List<string> list = new List<string>();
		foreach (SPGroup referencedGroup in ReferencedGroups)
		{
			if (!referencedGroup.Hidden)
			{
				list.Add(AccessRequestsHelper.GetGroupRoleDefinitionNames(referencedGroup, roleAssignments, SPUtility.IsCompatibilityLevel15Up, wrapInDescriptionTooltip: true));
			}
		}
		return list.ToArray();
	}

	private string[] GetRoleDefinitionNameLines()
	{
		List<string> list = new List<string>();
		foreach (SPRoleDefinition referencedRoleDefinition in ReferencedRoleDefinitions)
		{
			list.Add(string.Format(CultureInfo.InvariantCulture, "<span class=\"ms-tooltip\" title=\"{0}\">{1}</span>", new object[2]
			{
				SPHttpUtility.HtmlEncode(referencedRoleDefinition.Description),
				SPHttpUtility.HtmlEncode(referencedRoleDefinition.Name)
			}));
		}
		return list.ToArray();
	}

	private string SerializeSharingInfoToJson(SPObjectSharingInformation sharingInfo)
	{
		if (sharingInfo == null)
		{
			return string.Empty;
		}
		List<SPObjectSharingInformationUser> sharedWithUsers = sharingInfo.GetSharedWithUsers();
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("{");
		stringBuilder.Append("\"HasEditRole\":");
		stringBuilder.Append((StandardRoles.Editor != null) ? "true" : "false");
		stringBuilder.Append(",");
		stringBuilder.Append("\"HasViewRole\":");
		stringBuilder.Append((StandardRoles.Reader != null) ? "true" : "false");
		stringBuilder.Append(",");
		stringBuilder.Append("\"IsSharedWithMany\":");
		stringBuilder.Append(sharingInfo.IsSharedWithMany ? "true" : "false");
		stringBuilder.Append(",");
		stringBuilder.Append("\"IsSharedWithSecurityGroup\":");
		stringBuilder.Append(sharingInfo.IsSharedWithSecurityGroup ? "true" : "false");
		stringBuilder.Append(",");
		stringBuilder.Append("\"IsSharedWithGuest\":");
		stringBuilder.Append(sharingInfo.IsSharedWithGuest ? "true" : "false");
		stringBuilder.Append(",");
		if (sharingInfo.IsSharedWithGuest)
		{
			stringBuilder.Append("\"AnonymousViewLink\":\"");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(sharingInfo.AnonymousViewLink));
			stringBuilder.Append("\",");
			stringBuilder.Append("\"AnonymousEditLink\":\"");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(sharingInfo.AnonymousEditLink));
			stringBuilder.Append("\",");
		}
		stringBuilder.Append("\"CanShareTargetSecurable\":");
		stringBuilder.Append(sharingInfo.CanBeShared ? "true" : "false");
		stringBuilder.Append(",");
		stringBuilder.Append("\"SharedUsers\":[");
		for (int i = 0; i < sharedWithUsers.Count; i++)
		{
			SPObjectSharingInformationUser sPObjectSharingInformationUser = sharedWithUsers[i];
			stringBuilder.Append("{");
			stringBuilder.Append("\"id\":\"");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(sPObjectSharingInformationUser.ID.ToString(CultureInfo.InvariantCulture)));
			stringBuilder.Append("\",");
			stringBuilder.Append("\"title\":\"");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(sPObjectSharingInformationUser.Name));
			stringBuilder.Append("\",");
			stringBuilder.Append("\"email\":\"");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(sPObjectSharingInformationUser.Email));
			stringBuilder.Append("\"}");
			if (i < sharedWithUsers.Count - 1)
			{
				stringBuilder.Append(",");
			}
		}
		stringBuilder.Append("]");
		stringBuilder.Append("}");
		return stringBuilder.ToString();
	}

	private bool TryGetFirstAssociatedGroupId(Dictionary<int, bool> referencedGroupDict, out int firstAssociatedGroupId)
	{
		return SPSharingHelper.TryGetFirstAssociatedGroupId(referencedGroupDict, out firstAssociatedGroupId);
	}

	private string GetAddToGroupModeName()
	{
		SPGroup byID = ReferencedGroups.GetByID(GroupId);
		string result = string.Empty;
		if (byID != null)
		{
			result = byID.Name;
		}
		return result;
	}

	private void EnsureReferencedRoleDefinitions()
	{
		if (m_referencedRoleDefinitions == null)
		{
			if (CanGrantPermission)
			{
				m_referencedRoleDefinitions = SPSharingPermissionsHelper.GetAssociatedRoleDefinitions(TargetWeb, UseStandardRoles, out m_defaultRoleDefinitionId);
			}
			else
			{
				m_referencedRoleDefinitions = new List<SPRoleDefinition>();
			}
		}
	}

	private static void ComputeUniqueSecurableUrlAndTitle(SPSecurableObject securableObject, out string url, out string title)
	{
		url = null;
		title = null;
		if (securableObject is SPListItem sPListItem)
		{
			url = sPListItem.Url;
			title = sPListItem.DisplayName;
		}
		else if (securableObject is SPList sPList)
		{
			url = sPList.DefaultViewUrl;
			title = sPList.Title;
		}
		else if (securableObject is SPWeb sPWeb)
		{
			url = sPWeb.Url;
			title = sPWeb.Title;
		}
	}

	private bool IsGroupSelected(string itemValue)
	{
		if (!string.IsNullOrEmpty(itemValue))
		{
			return itemValue.StartsWith("group:", StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	private bool TryGetSelectedGroup(bool addToGroup, out SPGroup selectedGroup)
	{
		bool result = false;
		selectedGroup = null;
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			string selectedItemValue = SelectedItemValue;
			if (IsGroupSelected(selectedItemValue))
			{
				result = true;
				string s = selectedItemValue.Substring("group:".Length);
				int id = int.Parse(s, CultureInfo.InvariantCulture);
				selectedGroup = ReferencedGroups.GetByID(id);
			}
		}
		else if (addToGroup)
		{
			result = true;
			int id2 = int.Parse(SelectedItemValue, CultureInfo.InvariantCulture);
			selectedGroup = ReferencedGroups.GetByID(id2);
		}
		return result;
	}

	private SPRoleDefinition GetRoleDefinitionFromSelection()
	{
		SPRoleDefinition result = null;
		SPRoleDefinitionCollection roleDefinitions = TargetWeb.RoleDefinitions;
		string selectedItemValue = SelectedItemValue;
		if (!IsGroupSelected(selectedItemValue))
		{
			string s = selectedItemValue.Substring("role:".Length);
			result = roleDefinitions.GetById(int.Parse(s, CultureInfo.InvariantCulture));
		}
		return result;
	}

	private bool HasGroupInResolvedEntities(ArrayList resolvedEntities)
	{
		return SPSharingPermissionsHelper.ResolvedEntitiesContainGroup(resolvedEntities);
	}

	private void InitListAndItemInListOrDocLib(out SPList list, out SPListItem item)
	{
		SPSharingHelper.InitListAndItemInListOrDocLib(out list, out item);
	}

	private void InitListAndItem(out SPList list, out SPListItem item)
	{
		list = Securable as SPList;
		if (list == null)
		{
			item = Securable as SPListItem;
			if (item != null)
			{
				list = item.ParentList;
			}
		}
		else
		{
			item = null;
		}
	}

	private void AddRequestOrInvitation(AddRequestOrInviteCallback callback)
	{
		SPUser reqBy = base.Web.CurrentUser;
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(GetResourceString("PageSecurityValidationFailed"));
		}
		SPList list = null;
		SPListItem item = null;
		InitListAndItem(out list, out item);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(SPFarm.Local, new Uri(TargetWeb.Site.Url), contextSite: true, SPSecurity.GetDefaultUserToken());
			using SPWeb sPWeb = sPSite.OpenWeb(TargetWeb.ServerRelativeUrl);
			sPWeb.AllowUnsafeUpdates = true;
			SPAccessRequestList targetAccessRequestList = new SPAccessRequestList(sPWeb.FirstUniqueAncestorWeb, createIfAbsent: true);
			callback(targetAccessRequestList, reqBy, list, item);
		});
	}

	private void PrepareStrategyForAccessRequests(SharingStrategy strategy, SPUserCollection resolvedUsers, List<SPUserInfo> userInfoList, bool sendWelcomeEmail, string emailSubject, string emailBody, List<int> accReqUserIds)
	{
		strategy.PerformSharing = delegate
		{
			EnforceNoAdditionalManagePermissionsInScope();
			Dictionary<int, SPUser> combinedUsers = new Dictionary<int, SPUser>();
			List<string> list = new List<string>();
			if (resolvedUsers.Count != 0)
			{
				foreach (SPUser resolvedUser in resolvedUsers)
				{
					combinedUsers[resolvedUser.ID] = resolvedUser;
				}
			}
			if (userInfoList.Count != 0)
			{
				foreach (SPUserInfo userInfo in userInfoList)
				{
					SPUser byLoginNoThrow = resolvedUsers.GetByLoginNoThrow(userInfo.LoginName);
					if (byLoginNoThrow == null)
					{
						SPPrincipalInfo sPPrincipalInfo = SPUtility.ResolvePrincipal(base.Web, userInfo.LoginName, SPPrincipalType.All, SPPrincipalSource.All, null, inputIsEmailOnly: false);
						if (sPPrincipalInfo != null)
						{
							if (sPPrincipalInfo.PrincipalId < 0)
							{
								base.Web.SiteUsers.Add(sPPrincipalInfo.LoginName, sPPrincipalInfo.Email, sPPrincipalInfo.DisplayName, string.Empty);
							}
							else
							{
								ULS.SendTraceTag(7115202u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "User '" + userInfo.LoginName + "' for web '" + base.Web.Url + "' resolved from the user info list on the second attempt.");
							}
							list.Add(sPPrincipalInfo.LoginName);
						}
						else
						{
							ULS.SendTraceTag(7115203u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Could not resolve user '" + userInfo.LoginName + "' for web '" + base.Web.Url + "'.");
						}
					}
				}
				if (list.Count > 0)
				{
					SPUserCollection collection = base.Web.SiteUsers.GetCollection(list.ToArray());
					int num = 0;
					if (SPSharingEmailHelper.AccessRequestEmailImprovementsEnabled() && collection.Count != list.Count)
					{
						ULS.SendTraceTag(7115204u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SiteUsers.GetCollection did not return the same number of results ({0}) as requested: {1}", collection.Count, list.Count);
					}
					foreach (SPUser item in collection)
					{
						combinedUsers[item.ID] = item;
						if (num < list.Count && !item.LoginName.Equals(list[num], StringComparison.OrdinalIgnoreCase))
						{
							ULS.SendTraceTag(7115205u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "newly added user LoginName '{0}' does not match the passed in user.LoginName '{1}'", list[num], item.LoginName);
							num++;
						}
					}
				}
			}
			if (combinedUsers.Count > 0)
			{
				AddRequestOrInvitation(delegate(SPAccessRequestList targetAccessRequestList, SPUser reqBy, SPList sPList, SPListItem item)
				{
					AccessInformation.ReobtainSecurableObjectAfterElevation(Securable, delegate(SPSecurableObject elevatedSecurable)
					{
						ULS.SendTraceTag(7115206u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "ObjectSharingContext::PrepareStrategyForAccessRequests - Add Access Request(s) on behalf start.");
						string text = "";
						if (item != null)
						{
							text = item.Name;
						}
						else if (sPList != null)
						{
							text = sPList.Title;
						}
						else if (base.Web != null)
						{
							text = base.Web.Title;
						}
						string resourceString = GetResourceString("aclinv_JustificationText", text, "{0}");
						if (targetAccessRequestList.AddPendingRequestBulk(elevatedSecurable, base.Web, sPList, item, reqBy, combinedUsers.Values, resourceString, sendWelcomeEmail, emailSubject, emailBody, accReqUserIds))
						{
							ULS.SendTraceTag(7115207u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "ObjectSharingContext::PrepareStrategyForAccessRequests - Add Access Request(s) on behalf success.");
						}
					});
				});
				strategy.State[SharingStrategy.AccessRequestKey] = combinedUsers.Values;
				SPSharedWithHelper.AddPrincipalsToSharedWithField(base.Web, TargetSecurable, combinedUsers.Values);
			}
		};
	}

	private void GetInvitationInfo(bool includeAnonymousEmail, bool addToGroup, out SPGroup group, out SPRoleDefinition roleDef, out bool includeAnonymousLink, out string anonymousLink)
	{
		group = null;
		roleDef = null;
		includeAnonymousLink = false;
		anonymousLink = null;
		bool flag = false;
		bool readWrite = false;
		SPBasePermissions sPBasePermissions = SPBasePermissions.EmptyMask;
		if (TryGetSelectedGroup(addToGroup, out group) || (MembersCanShareMode && base.UIMode == AclUIMode.WEB && SPMembersCanShareUtility.TryGetDefaultMemberGroup(TargetWeb, out group)))
		{
			if (includeAnonymousEmail)
			{
				sPBasePermissions |= SPSharingPermissionsHelper.GetCombinedPermissionsForPrincipal(Securable, group);
			}
		}
		else
		{
			roleDef = GetRoleDefinitionFromSelection();
			if (includeAnonymousEmail)
			{
				sPBasePermissions = roleDef.BasePermissions;
			}
		}
		if (includeAnonymousEmail)
		{
			if (HasStandardRoles)
			{
				flag = true;
				readWrite = StandardRoles.Editor != null && roleDef.Id == StandardRoles.Editor.Id;
			}
			else if (sPBasePermissions != SPBasePermissions.EmptyMask)
			{
				flag = true;
				readWrite = SPSharingPermissionsHelper.PermissionsAreAtLeastContributorLevel(sPBasePermissions);
			}
		}
		if (flag)
		{
			if (CanSendLink)
			{
				anonymousLink = SPSharingByLinkHelper.EnsureSharingLink(Securable, readWrite);
			}
			if (!string.IsNullOrEmpty(anonymousLink))
			{
				includeAnonymousLink = true;
			}
		}
	}

	private void PrepareStrategyForInvitations(SharingStrategy strategy, List<string> externalUserList, bool includeAnonymousEmail, string emailSubject, string emailBody, bool addToGroup)
	{
		SPGroup group = null;
		SPRoleDefinition roleDef = null;
		bool includeAnonymousLink = false;
		string anonymousLink = null;
		if (SPMembersCanShareUtility.CanMembersShareWebs(TargetWeb) && SPMembersCanShareUtility.TryGetDefaultMemberGroup(TargetWeb, out var memberGroup))
		{
			strategy.State[SharingStrategy.GroupKey] = memberGroup;
		}
		strategy.PerformSharing = delegate
		{
			GetInvitationInfo(includeAnonymousEmail, addToGroup, out group, out roleDef, out includeAnonymousLink, out anonymousLink);
			AddRequestOrInvitation(delegate(SPAccessRequestList targetAccessRequestList, SPUser reqBy, SPList list, SPListItem item)
			{
				IEnumerable<SPInvitationCreationResult> value = targetAccessRequestList.AddPendingInvitation(TargetWeb, list, item, reqBy, externalUserList, group, roleDef, includeAnonymousLink, HasStandardRoles, emailSubject, emailBody);
				strategy.State[SharingStrategy.InvitationResultKey] = value;
			});
		};
	}

	private void PrepareStrategyForGroupSharing(SharingStrategy strategy, SPGroup group, List<SPUserInfo> userInfoList, List<string> groupList, SPUserCollection resolvedUserCollection)
	{
		SPSharingHelper.PrepareStrategyForGroupSharing(strategy, group, userInfoList, groupList, resolvedUserCollection);
	}

	private void EnforceNoAdditionalManagePermissionsInScope()
	{
		SPSharingHelper.EnforceNoAdditionalManagePermissionsInScope();
	}

	private SPUserCollection InitResolvedUserCollection(List<string> userList, List<SPUserInfo> userInfoList)
	{
		SPUserCollection collectionCore = base.Web.SiteUsers.GetCollectionCore(userList.ToArray(), SPUserCollectionFlags.UCF_FetchExtToken | SPUserCollectionFlags.UCF_FetchSTSToken);
		if (userInfoList != null)
		{
			foreach (SPUser item in collectionCore)
			{
				for (int i = 0; i < userInfoList.Count; i++)
				{
					if (userInfoList[i].LoginName.Equals(item.LoginName, StringComparison.OrdinalIgnoreCase))
					{
						userInfoList.RemoveAt(i);
						break;
					}
				}
			}
		}
		return collectionCore;
	}

	private void PrepareStrategyForCreatingSharingLink(SharingStrategy strategy, SPGroup group, SPRoleDefinition roleDef)
	{
		AnonymousLinkType anonymousLinkType = SPSharingByLinkHelper.GetAnonymousLinkTypeFromPermissionsRequested(TargetSecurable, group, roleDef, HasStandardRoles);
		if (anonymousLinkType != AnonymousLinkType.None)
		{
			strategy.EnableAnonymousLink = delegate
			{
				bool readWrite = anonymousLinkType == AnonymousLinkType.Edit;
				strategy.State[SharingStrategy.AnonymousLinkKey] = SPSharingByLinkHelper.EnsureSharingLink(TargetSecurable, readWrite);
			};
		}
	}

	private void PrepareArbitraryRolesStrategyForDocumentSharing(SharingStrategy strategy, List<SPUserInfo> userInfoList, List<string> userList, List<string> groupList, SPUserCollection resolvedUsers, bool includeAnonymousLink, bool propagateAcl)
	{
		EnforceNoAdditionalManagePermissionsInScope();
		SPRoleDefinitionBindingCollection roleBindings = GetRoleBindingsFromSelection();
		bool flag = false;
		if (IntendedForSharing)
		{
			flag = !includeAnonymousLink && !SPSharingPermissionsHelper.NeedsExtraPermissions(Securable, base.Web, userInfoList, userList, groupList, roleBindings);
		}
		strategy.AlreadyHasSufficientPermissions = flag;
		if (flag)
		{
			strategy.PerformSharing = null;
			return;
		}
		strategy.PerformSharing = delegate
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Grant permissions on any securable object", TaggingUtilities.ReserveTag(7115212u), TaggingUtilities.ReserveTag(7115213u), TaggingUtilities.ReserveTag(7115214u));
			try
			{
				if (roleBindings != null && roleBindings.Count > 0)
				{
					List<UserSharingResult> list = new List<UserSharingResult>();
					List<DocumentSharingKnownPrincipal> list2 = new List<DocumentSharingKnownPrincipal>();
					SPRoleDefinition principalRoleDefinition = roleBindings[0];
					if (userInfoList.Count != 0)
					{
						foreach (SPUserInfo userInfo in userInfoList)
						{
							UserSharingResult userSharingResult = new UserSharingResult();
							SPRoleAssignment principalRoleAssignment = new SPRoleAssignment(userInfo.LoginName, userInfo.Email, userInfo.Name, userInfo.Notes);
							userSharingResult.DisplayName = userInfo.Name;
							userSharingResult.Email = userInfo.Email;
							userSharingResult.User = userInfo.LoginName;
							userSharingResult.IsUserKnown = true;
							list.Add(userSharingResult);
							list2.Add(new DocumentSharingKnownPrincipal(userInfo.LoginName, principalIsGroup: false, IntendedForSharing, principalRoleDefinition, principalRoleAssignment));
						}
					}
					if (userList.Count != 0)
					{
						SPUserCollection sPUserCollection = ((resolvedUsers == null) ? base.Web.SiteUsers.GetCollection(userList.ToArray()) : resolvedUsers);
						foreach (SPUser item in sPUserCollection)
						{
							SPRoleAssignment principalRoleAssignment2 = new SPRoleAssignment(item);
							UserSharingResult userSharingResult2 = new UserSharingResult();
							list2.Add(new DocumentSharingKnownPrincipal(item.LoginName, principalIsGroup: false, IntendedForSharing, principalRoleDefinition, principalRoleAssignment2));
							userSharingResult2.DisplayName = item.Name;
							userSharingResult2.Email = item.Email;
							userSharingResult2.User = item.LoginName;
							userSharingResult2.IsUserKnown = true;
							list.Add(userSharingResult2);
						}
					}
					if (groupList.Count != 0)
					{
						SPGroupCollection collection = base.Web.SiteGroups.GetCollection(groupList.ToArray());
						foreach (SPGroup item2 in collection)
						{
							SPRoleAssignment principalRoleAssignment3 = new SPRoleAssignment(item2);
							UserSharingResult userSharingResult3 = new UserSharingResult();
							list2.Add(new DocumentSharingKnownPrincipal(item2.LoginName, principalIsGroup: true, IntendedForSharing, principalRoleDefinition, principalRoleAssignment3));
							userSharingResult3.DisplayName = item2.Name;
							userSharingResult3.Email = item2.DistributionGroupEmail;
							userSharingResult3.User = item2.LoginName;
							userSharingResult3.IsUserKnown = true;
							list.Add(userSharingResult3);
						}
					}
					strategy.State[SharingStrategy.ShareResultKey] = list;
					SPSharingPermissionsHelper.GrantPermissionsBulk(base.Web, TargetSecurable, list2, resolvedUsers, additivePermissions: true, propagateAcl);
				}
				sPReliabilityMonitor.Success();
			}
			catch (Exception ex)
			{
				SharingMonitoringHelper.LogMonitoringFailure(sPReliabilityMonitor, ex);
				throw;
			}
		};
		if (includeAnonymousLink && roleBindings != null && roleBindings.Count > 0)
		{
			SPRoleDefinition roleDef = roleBindings[0];
			PrepareStrategyForCreatingSharingLink(strategy, null, roleDef);
		}
	}

	private SqmShareFileType GetShareFileType(string name)
	{
		string extension = Path.GetExtension(name);
		return extension.TrimStart('.').ToUpperInvariant() switch
		{
			"XLSX" => SqmShareFileType.XLSX, 
			"DOCX" => SqmShareFileType.DOCX, 
			"PPTX" => SqmShareFileType.PPTX, 
			"XLS" => SqmShareFileType.XLS, 
			"DOC" => SqmShareFileType.DOC, 
			"PPT" => SqmShareFileType.PPT, 
			"JPG" => SqmShareFileType.JPG, 
			"PNG" => SqmShareFileType.PNG, 
			"PDF" => SqmShareFileType.PDF, 
			"GIF" => SqmShareFileType.GIF, 
			_ => SqmShareFileType.Other, 
		};
	}

	private string GetMyPermissionsPageUrl()
	{
		return "MyPermissions.aspx";
	}

	private ObjectType TranslateUIModeToObjectType()
	{
		return base.UIMode switch
		{
			AclUIMode.WEB => ObjectType.WEB, 
			AclUIMode.LIST => ObjectType.LIST, 
			AclUIMode.GROUP => ObjectType.GROUP, 
			AclUIMode.DOCLIB => ObjectType.DOCLIB, 
			AclUIMode.DOCUMENT => ObjectType.DOCUMENT, 
			AclUIMode.FOLDER => ObjectType.FOLDER, 
			AclUIMode.LISTITEM => ObjectType.LISTITEM, 
			AclUIMode.DOCLIBFOLDER => ObjectType.DOCLIBFOLDER, 
			_ => ObjectType.GROUP, 
		};
	}

	internal bool CusValNoPermissionToInviteGroups_ServerValidate(ArrayList resolvedEntities)
	{
		bool result = true;
		if (AccessRequestMode)
		{
			result = !HasGroupInResolvedEntities(resolvedEntities);
		}
		return result;
	}

	internal bool CusValGroup_ServerValidate(bool addToGroup, string roleValue)
	{
		m_listitemValue = roleValue;
		if (TryGetSelectedGroup(addToGroup, out var selectedGroup))
		{
			return selectedGroup.CanCurrentUserEditMembership;
		}
		return true;
	}

	private void PrepareStandardRolesStrategyForDocumentSharing(SharingStrategy strategy, List<SPUserInfo> userInfoList, List<string> groupList, SPUserCollection resolvedUsers, bool sendWelcomeEmail, string emailBody, bool includeAnonymousLink, bool propagateAcl)
	{
		strategy.PerformSharing = delegate
		{
			bool flag = SPContext.Current.Web != null && SPContext.Current.Web.WebTemplate == "SPSPERS";
			uint startTag;
			uint successTag;
			uint unexpectedFailureTag;
			string scenarioName;
			if (MembersCanShareMode)
			{
				if (flag)
				{
					startTag = TaggingUtilities.ReserveTag(7115215u);
					successTag = TaggingUtilities.ReserveTag(7115216u);
					unexpectedFailureTag = TaggingUtilities.ReserveTag(7115217u);
					scenarioName = "MySite - MembersCanShare documents and folders";
				}
				else
				{
					startTag = TaggingUtilities.ReserveTag(7115218u);
					successTag = TaggingUtilities.ReserveTag(7115219u);
					unexpectedFailureTag = TaggingUtilities.ReserveTag(7115220u);
					scenarioName = "MembersCanShare documents and folders";
				}
			}
			else if (flag)
			{
				startTag = TaggingUtilities.ReserveTag(7115221u);
				successTag = TaggingUtilities.ReserveTag(7115222u);
				unexpectedFailureTag = TaggingUtilities.ReserveTag(7115223u);
				scenarioName = "MySite - Full Control Share documents and folders";
			}
			else
			{
				startTag = TaggingUtilities.ReserveTag(7115224u);
				successTag = TaggingUtilities.ReserveTag(7115225u);
				unexpectedFailureTag = TaggingUtilities.ReserveTag(7115226u);
				scenarioName = "Full Control Share documents and folders";
			}
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag);
			try
			{
				FindResourceUrlForItem(out var inItem, out var inList, out var inWeb, out var sqmShareFileType);
				Role role = Role.None;
				SqmSharePermissionLevel sqmShareLevel = SqmSharePermissionLevel.Other;
				GetSimpleRoleType(out role, out sqmShareLevel);
				List<UserRoleAssignment> list = new List<UserRoleAssignment>();
				foreach (SPUserInfo userInfo in userInfoList)
				{
					UserRoleAssignment item = new UserRoleAssignment(userInfo.LoginName, role);
					list.Add(item);
				}
				if (resolvedUsers != null && resolvedUsers.Count > 0)
				{
					SPUserCollection sPUserCollection = resolvedUsers;
					foreach (SPUser item4 in sPUserCollection)
					{
						UserRoleAssignment item2 = new UserRoleAssignment(item4.LoginName, role);
						list.Add(item2);
					}
				}
				if (groupList.Count != 0)
				{
					SPGroupCollection collection = base.Web.SiteGroups.GetCollection(groupList.ToArray());
					foreach (SPGroup item5 in collection)
					{
						UserRoleAssignment item3 = new UserRoleAssignment(item5.LoginName, role);
						list.Add(item3);
					}
				}
				int value = resolvedUsers.Count + groupList.Count + userInfoList.Count;
				SQM.AddTo3WideStream(SQMDP.DATAID_MYBRARYFILESHARING, (uint)sqmShareLevel, (uint)sqmShareFileType, (uint)value);
				List<UserSharingResult> value2 = UpdateDocumentSharingInfo(inWeb, inList, inItem, list, IntendedForSharing, resolvedUsers, sendWelcomeEmail, emailBody, includeAnonymousLink, propagateAcl);
				strategy.State[SharingStrategy.ShareResultKey] = value2;
				if (MembersCanShareMode)
				{
					AuditLogDocumentShareAction(groupList, userInfoList, resolvedUsers, role);
				}
				sPReliabilityMonitor.Success();
			}
			catch (Exception ex)
			{
				SharingMonitoringHelper.LogMonitoringFailure(sPReliabilityMonitor, ex);
				throw;
			}
		};
		strategy.SendResourceMail = delegate
		{
		};
	}

	private void FindResourceUrlForItem(out SPListItem inItem, out SPList inList, out SPWeb inWeb, out SqmShareFileType sqmShareFileType)
	{
		sqmShareFileType = SqmShareFileType.Other;
		switch (base.UIMode)
		{
		case AclUIMode.DOCLIB:
			inItem = null;
			inList = m_list;
			inWeb = inList.ParentWeb;
			sqmShareFileType = SqmShareFileType.Folder;
			break;
		case AclUIMode.DOCUMENT:
		case AclUIMode.DOCLIBFOLDER:
			inItem = Securable as SPListItem;
			inList = inItem.ParentList;
			inWeb = inList.ParentWeb;
			if (inItem.Folder != null)
			{
				if (inItem.ProgId.Equals("SharePoint.DocumentSet", StringComparison.Ordinal))
				{
					sqmShareFileType = SqmShareFileType.Docset;
				}
				else
				{
					sqmShareFileType = SqmShareFileType.Folder;
				}
			}
			else if (inItem.File != null)
			{
				sqmShareFileType = GetShareFileType(inItem.File.Name);
			}
			break;
		default:
			throw new InvalidOperationException("PerformDocumentSharing can only be called for items in libraries.");
		}
	}

	private void GetSimpleRoleType(out Role role, out SqmSharePermissionLevel sqmShareLevel)
	{
		SPRoleDefinitionBindingCollection roleBindingsFromSelection = GetRoleBindingsFromSelection();
		SPRoleDefinition sPRoleDefinition = null;
		if (roleBindingsFromSelection.Count > 0)
		{
			sPRoleDefinition = roleBindingsFromSelection[0];
			int roleDefinitionIdFromWeb = SPDocumentSharingManager.GetRoleDefinitionIdFromWeb(sPRoleDefinition.ParentWeb, Role.Edit);
			int roleDefinitionIdFromWeb2 = SPDocumentSharingManager.GetRoleDefinitionIdFromWeb(sPRoleDefinition.ParentWeb, Role.View);
			role = Role.None;
			sqmShareLevel = SqmSharePermissionLevel.Other;
			if (sPRoleDefinition.Id == roleDefinitionIdFromWeb2)
			{
				role = Role.View;
				sqmShareLevel = SqmSharePermissionLevel.ViewOnly;
				return;
			}
			if (sPRoleDefinition.Id == roleDefinitionIdFromWeb)
			{
				role = Role.Edit;
				sqmShareLevel = SqmSharePermissionLevel.ViewAndEdit;
				return;
			}
			if (sPRoleDefinition.Type == SPRoleType.Administrator)
			{
				role = Role.Owner;
				sqmShareLevel = SqmSharePermissionLevel.FullControl;
				return;
			}
			throw new InvalidOperationException("PerformDocumentSharing can only be used with View, Edit or Owner roles.");
		}
		throw new InvalidOperationException("PerformDocumentSharing was called with no role definitions.");
	}

	private void AuditLogDocumentShareAction(List<string> groupList, List<SPUserInfo> userInfoList, SPUserCollection resolvedUsers, Role role)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (SPUserInfo userInfo in userInfoList)
		{
			stringBuilder.Append(userInfo.LoginName + ", ");
		}
		foreach (SPUser resolvedUser in resolvedUsers)
		{
			stringBuilder.Append(resolvedUser.LoginName + ", ");
		}
		foreach (string group in groupList)
		{
			stringBuilder.Append(group + ", ");
		}
		SPAudit.WriteAuditEvent(TargetWeb, TargetWeb.Url, AuditEventType, SPAuditEventType.SecGroupMemberAdd, "SHAREPOINT", "ACLINV.ASPX_MEMBERSCANSHARE", string.Format(CultureInfo.InvariantCulture, "<Sharer>{0}</Sharer><Sharees>{1}</Sharees><Role>{2}</Role>", new object[3] { TargetWeb.CurrentUser, stringBuilder, role }));
	}

	private List<UserSharingResult> UpdateDocumentSharingInfo(SPWeb inWeb, SPList inList, SPListItem inItem, List<UserRoleAssignment> userRoleAssignments, bool validateExistingPermissions, SPUserCollection resolvedUsers, bool sendWelcomeEmail, string emailBody, bool includeAnonymousLink, bool propagateAcl)
	{
		return SPDocumentSharingManager.UpdateDocumentSharingInfo(inWeb, inList, inItem, userRoleAssignments, validateExistingPermissions, resolvedUsers, additiveMode: true, sendWelcomeEmail, emailBody, includeAnonymousLink, propagateAcl);
	}

	private void ComputeNotificationScriptParameters(out string itemName, out string iconLocation)
	{
		itemName = m_cba.StrName;
		iconLocation = null;
		if (base.UIMode == AclUIMode.WEB)
		{
			if (Securable is SPWeb sPWeb)
			{
				iconLocation = (string.IsNullOrEmpty(sPWeb.SiteLogoUrl) ? sPWeb.Site.MakeFullUrl(SPUtility.GetLayoutsFolder(sPWeb) + "/images/siteicon.png") : sPWeb.SiteLogoUrl);
			}
		}
		else
		{
			if ((base.UIMode != AclUIMode.DOCUMENT && base.UIMode != AclUIMode.DOCLIBFOLDER) || !(Securable is SPListItem { Web: var web, File: var file } sPListItem))
			{
				return;
			}
			if (file != null)
			{
				iconLocation = web.Site.MakeFullUrl(SPUtility.GetLayoutsFolder(web) + "/images/" + file.IconUrl);
				return;
			}
			SPFolder folder = sPListItem.Folder;
			if (folder != null)
			{
				string progID = folder.ProgID;
				if (!string.IsNullOrWhiteSpace(progID))
				{
					string text = SPUtility.MapToIcon(web, folder.Url, progID);
					iconLocation = text;
				}
				if (string.IsNullOrWhiteSpace(iconLocation))
				{
					iconLocation = "folder.gif";
				}
				iconLocation = web.Site.MakeFullUrl(SPUtility.GetLayoutsFolder(web) + "/images/" + iconLocation);
			}
		}
	}

	private SharingResult GetSharingResults(SharingStrategy strategy, bool hasInternalUsersOrGroups, bool hasExternalUsers, bool includeAnonymousLink, List<SPUserInfo> userInfoList, List<string> userList, List<string> groupList, SPUserCollection resolvedUserCollection)
	{
		SharingResult sharingResult = new SharingResult();
		ComputeNotificationScriptParameters(out var itemName, out var iconLocation);
		sharingResult.IconUrl = iconLocation;
		sharingResult.Name = itemName;
		sharingResult.Url = m_cba.StrUrl;
		if (strategy.State.ContainsKey(SharingStrategy.InvitationResultKey))
		{
			sharingResult.InvitedUsers = strategy.State[SharingStrategy.InvitationResultKey] as List<SPInvitationCreationResult>;
		}
		if (strategy.State.ContainsKey(SharingStrategy.AccessRequestKey))
		{
			sharingResult.UsersWithAccessRequests = new SPSharingUserCollection(strategy.State[SharingStrategy.AccessRequestKey] as IEnumerable<SPUser>);
			sharingResult.StatusCode = SharingOperationStatusCode.AccessRequestsQueued;
		}
		List<UserSharingResult> uniquelyPermissionedUsers = new List<UserSharingResult>();
		if (strategy.State.ContainsKey(SharingStrategy.ShareResultKey))
		{
			uniquelyPermissionedUsers = strategy.State[SharingStrategy.ShareResultKey] as List<UserSharingResult>;
		}
		sharingResult.UniquelyPermissionedUsers = uniquelyPermissionedUsers;
		List<UserSharingResult> list = new List<UserSharingResult>();
		if (strategy.State.ContainsKey(SharingStrategy.UsersAddedToGroupKey))
		{
			if (strategy.State[SharingStrategy.UsersAddedToGroupKey] is SPUserCollection sPUserCollection)
			{
				foreach (SPUser item in sPUserCollection)
				{
					UserSharingResult userSharingResult = new UserSharingResult();
					userSharingResult.DisplayName = item.Name;
					userSharingResult.Status = true;
					userSharingResult.IsUserKnown = true;
					userSharingResult.Email = item.Email;
					userSharingResult.User = item.LoginName;
					list.Add(userSharingResult);
				}
				if (strategy.State.ContainsKey(SharingStrategy.GroupKey))
				{
					sharingResult.GroupUsersAddedTo = strategy.State[SharingStrategy.GroupKey] as SPGroup;
				}
			}
			if (userInfoList != null)
			{
				foreach (SPUserInfo userInfo in userInfoList)
				{
					UserSharingResult userSharingResult2 = new UserSharingResult();
					userSharingResult2.DisplayName = userInfo.Name;
					userSharingResult2.Email = userInfo.Email;
					userSharingResult2.Status = true;
					userSharingResult2.IsUserKnown = true;
					list.Add(userSharingResult2);
				}
			}
			sharingResult.UsersAddedToGroup = list;
		}
		sharingResult.UniquelyPermissionedUsers = uniquelyPermissionedUsers;
		if (groupList.Count != 0)
		{
			SPGroupCollection collection = base.Web.SiteGroups.GetCollection(groupList.ToArray());
			sharingResult.GroupsSharedWith = collection;
		}
		return sharingResult;
	}

	protected internal void SendResourceIsAvailableNotification(ArrayList pickerEntities, SPUserCollection resolvedUsers, List<int> userIdNotificationExclusionList, string subject, string message, string anonymousLink, bool addToGroup)
	{
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			SPSharingHelper.SendResourceIsAvailableNotification(pickerEntities, resolvedUsers, userIdNotificationExclusionList, message, anonymousLink);
			return;
		}
		List<string> list = new List<string>();
		StringBuilder stringBuilder = new StringBuilder();
		foreach (PickerEntity pickerEntity in pickerEntities)
		{
			AddToMailToList(list, pickerEntity);
		}
		if (list.Count == 0)
		{
			ULS.SendTraceTag(7115227u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ObjectSharingContext::SendResourceIsAvailableNotification was called with mailToList.Count == 0. This could mean that the users may not have been correctly resolved.Aborting sending email since I cannot find any users.");
			return;
		}
		subject = subject.Trim();
		message = message.Trim();
		if (!TryGetSelectedGroup(addToGroup, out var selectedGroup))
		{
			stringBuilder.Append(m_cba.StrMailBody);
			stringBuilder.Append("<br />");
			stringBuilder.Append("<br />");
			stringBuilder.Append(SPHttpUtility.HtmlEncode(message));
		}
		else
		{
			string text = TargetWeb.Url + "/" + SPUtility.GetLayoutsFolder(base.SharingInputs.Web.Site) + "/people.aspx?MembershipGroupId=" + SPHttpUtility.UrlKeyValueEncode(selectedGroup.ID.ToString(CultureInfo.InvariantCulture));
			string valueToEncode = string.Empty;
			SPListItem itemById = base.Web.SiteUserInfoList.GetItemById(selectedGroup.ID);
			SPFieldMultiLineText sPFieldMultiLineText = (SPFieldMultiLineText)base.Web.SiteUserInfoList.Fields[SPBuiltInFieldId.Notes];
			object obj = itemById[sPFieldMultiLineText.InternalName];
			string text2 = SPHttpUtility.ConvertSimpleHtmlToText((string)obj, -1);
			if (text2 == null)
			{
				text2 = string.Empty;
			}
			if (!string.IsNullOrEmpty(text2))
			{
				valueToEncode = "\n" + SPResource.GetString("ACLAddGroupBodyDesc", text2);
			}
			string text3 = string.Empty;
			if (!string.IsNullOrEmpty(selectedGroup.DistributionGroupEmail))
			{
				text3 = "\n" + SPResource.GetString("ACLAddGroupBodyDLEmail", SPHttpUtility.HtmlEncode(selectedGroup.DistributionGroupEmail));
			}
			stringBuilder.Append(SPResource.GetString("ACLAddGroupBody", SPHttpUtility.HtmlEncode(selectedGroup.Name), SPHttpUtility.HtmlEncode(base.Web.CurrentUser.Name), SPHttpUtility.HtmlEncode(base.Web.CurrentUser.LoginName), SPHttpUtility.HtmlEncode(valueToEncode), SPHttpUtility.HtmlEncode(message), "<a href=\"" + SPHttpUtility.UrlPathEncode(TargetWeb.Url, allowHashParameter: true, encodeUnicodeCharacters: false) + "\">" + SPHttpUtility.HtmlEncode(TargetWeb.Url) + "</a>", text3, "<a href=\"" + SPHttpUtility.UrlPathEncode(text, allowHashParameter: true, encodeUnicodeCharacters: false) + "\">" + SPHttpUtility.HtmlEncode(text) + "</a>"));
		}
		stringBuilder.Replace("\n", "<br />");
		stringBuilder.Append("<br />");
		stringBuilder.Append("<br />");
		foreach (string item in list)
		{
			if (!SPUtility.SendEmail(TargetWeb, fAppendHtmlTag: true, fHtmlEncode: false, item, subject, stringBuilder.ToString(), appendFooter: true))
			{
				throw new SPException(SPResource.GetString("AclEmailErr"));
			}
		}
	}

	private void AddToMailToList(List<string> mailToList, PickerEntity entity)
	{
		if (PeopleEditor.FIsEntityFromAcceptAnyEmailAddress(entity))
		{
			return;
		}
		if (!entity.EntityData.ContainsKey(PeopleEditor.PeopleInfo.SPGroupId))
		{
			SPUser byLoginNoThrow = TargetWeb.Users.GetByLoginNoThrow(entity.Key);
			if (byLoginNoThrow != null && !string.IsNullOrEmpty(byLoginNoThrow.Email))
			{
				mailToList.Add(byLoginNoThrow.Email);
				return;
			}
			string text = (string)entity.EntityData[PeopleEditor.PeopleInfo.Email];
			if (!string.IsNullOrEmpty(text))
			{
				mailToList.Add(text);
				return;
			}
			ULS.SendTraceTag(7115230u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "ObjectSharingContext::AddToMailToList User entity with id {0} has NO email address associated. Cannot add the user to the resolved users list to send emails to.", entity.EntityLookupId);
		}
		else
		{
			if (!(entity.EntityData[PeopleEditor.PeopleInfo.SPGroupId] is string s))
			{
				return;
			}
			SPGroup byID = TargetWeb.SiteGroups.GetByID(int.Parse(s, CultureInfo.InvariantCulture));
			foreach (SPUser user in byID.Users)
			{
				if (!string.IsNullOrEmpty(user.Email))
				{
					mailToList.Add(user.Email);
					continue;
				}
				ULS.SendTraceTag(7115231u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "ObjectSharingContext::AddToMailToList user entity with id {0} has NO email address associated. Cannot add the user to the resolved users list to send emails to.", entity.EntityLookupId);
			}
		}
	}

	private void HandleNoAclEmailOnlySharing(List<SPUserInfo> userInfoList, List<string> userList, List<string> groupList, SPUserCollection resolvedUsers, ArrayList resolvedEntities, string emailSubject, string emailBody)
	{
		SPBasePermissions sPBasePermissions;
		if (base.UIMode == AclUIMode.WEB)
		{
			sPBasePermissions = SPBasePermissions.ViewPages;
		}
		else
		{
			if (base.UIMode != AclUIMode.DOCUMENT && base.UIMode != AclUIMode.DOCLIBFOLDER)
			{
				string output = string.Format(CultureInfo.InvariantCulture, "ObjectSharingContext.HandleNoAclEmailOnlySharing() Cannot share when the object being shared is {0}", new object[1] { base.UIMode });
				ULS.SendTraceTag(7639586u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, output);
				throw new InvalidOperationException(SPResource.GetString("MembersCanShareStrategyException"));
			}
			sPBasePermissions = SPBasePermissions.ViewListItems;
		}
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.EnumeratePermissions))
		{
			foreach (SPUser resolvedUser in resolvedUsers)
			{
				if ((Securable.GetUserEffectivePermissionsOptimized(resolvedUser) & sPBasePermissions) != sPBasePermissions)
				{
					ULS.SendTraceTag(7639587u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "ObjectSharingContext.HandleNoAclEmailOnlySharing() Cannot share link to user {0} becuase user does not have {1} permission to view the object.");
					throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "EmailRecipientNotEnoughPermission", resolvedUser.LoginName), -2130575137);
				}
				ULS.SendTraceTag(7639616u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "ObjectSharingContext.HandleNoAclEmailOnlySharing() Can share to User {0} as user has {1} permission to view the object.");
			}
		}
		SendResourceIsAvailableNotification(resolvedEntities, resolvedUsers, null, emailSubject, emailBody, null, addToGroup: false);
	}

	private void HandleInternalUsersOrGroups(SharingStrategy strategy, List<SPUserInfo> userInfoList, List<string> userList, List<string> groupList, SPUserCollection resolvedUsers, ArrayList resolvedEntities, bool sendWelcomeEmailChecked, string emailSubject, string emailBody, bool includeAnonymousLink, bool addToGroup, bool propagateAcl)
	{
		List<int> userIdNotificationExclusionList = null;
		if (MembersCanShareMode)
		{
			PrepareStrategyForMembersCanShare(strategy, userInfoList, groupList, resolvedUsers, includeAnonymousLink, sendWelcomeEmailChecked, emailBody, propagateAcl);
			ULS.SendTraceTag(7115232u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Aclinv::HandleInternalUsersOrGroups() - Sharing strategy used: PrepareStrategyForMembersCanShare ");
		}
		else if (AccessRequestMode)
		{
			userIdNotificationExclusionList = new List<int>();
			PrepareStrategyForAccessRequests(strategy, resolvedUsers, userInfoList, sendWelcomeEmailChecked, emailSubject, emailBody, userIdNotificationExclusionList);
			ULS.SendTraceTag(7115233u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Aclinv::HandleInternalUsersOrGroups() - Sharing strategy used: PrepareStrategyForAccessRequests ");
		}
		else
		{
			SPGroup selectedGroup = null;
			if (TryGetSelectedGroup(addToGroup, out selectedGroup))
			{
				PrepareStrategyForGroupSharing(strategy, selectedGroup, userInfoList, groupList, resolvedUsers);
				ULS.SendTraceTag(7115234u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Aclinv::HandleInternalUsersOrGroups() - Sharing strategy used: PrepareStrategyForGroupSharing ");
			}
			else if (CanGrantPermission)
			{
				if (UseStandardRoles)
				{
					PrepareStandardRolesStrategyForDocumentSharing(strategy, userInfoList, groupList, resolvedUsers, sendWelcomeEmailChecked, emailBody, includeAnonymousLink, propagateAcl);
					ULS.SendTraceTag(7115235u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Aclinv::HandleInternalUsersOrGroups() - Sharing strategy used: PrepareStandardRolesStrategyForDocumentSharing ");
				}
				else
				{
					PrepareArbitraryRolesStrategyForDocumentSharing(strategy, userInfoList, userList, groupList, resolvedUsers, includeAnonymousLink, propagateAcl);
					ULS.SendTraceTag(7115264u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Aclinv::HandleInternalUsersOrGroups() - Sharing strategy used: PrepareArbitraryRolesStrategyForDocumentSharing ");
				}
			}
		}
		if (sendWelcomeEmailChecked && strategy.SendResourceMail == null)
		{
			strategy.SendResourceMail = delegate
			{
				string anonymousLink = null;
				if (strategy.State.ContainsKey(SharingStrategy.AnonymousLinkKey))
				{
					anonymousLink = strategy.State[SharingStrategy.AnonymousLinkKey] as string;
				}
				ULS.SendTraceTag(7115265u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Aclinv::HandleInternalUsersOrGroups() - Calling SendResourceIsAvailableNotification");
				LogUserListEmailAddressesTag(TaggingUtilities.ReserveTag(7639617u), ULSTraceLevel.Medium, "ObjectSharingContext::HandleInternalUsersOrGroups:", " before SendResourceIsAvailableNotification()", null, null, null, null, resolvedUsers);
				SendResourceIsAvailableNotification(resolvedEntities, resolvedUsers, userIdNotificationExclusionList, emailSubject, emailBody, anonymousLink, addToGroup);
				LogUserListEmailAddressesTag(TaggingUtilities.ReserveTag(7639618u), ULSTraceLevel.Medium, "ObjectSharingContext::HandleInternalUsersOrGroups:", " after SendResourceIsAvailableNotification()", null, null, null, null, resolvedUsers);
			};
		}
		strategy.IsDeferred = false;
		strategy.ForInternalUsers = true;
		SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(MembersCanShareMode, delegate
		{
			strategy.Share();
		});
	}

	private void PrepareStrategyForMembersCanShare(SharingStrategy strategy, List<SPUserInfo> userInfoList, List<string> groupList, SPUserCollection resolvedUsers, bool includeAnonymousLink, bool sendWelcomeEmailChecked, string emailBody, bool propagateAcl)
	{
		SPSharingHelper.PrepareStrategyForMembersCanShare(strategy, PrepareStandardRolesStrategyForDocumentSharing, userInfoList, groupList, resolvedUsers, includeAnonymousLink, sendWelcomeEmailChecked, emailBody, propagateAcl);
	}

	private void HandleExternalUsers(SharingStrategy strategy, List<string> externalUsersList, bool includeAnonymousLink, string emailSubject, string emailBody, bool addToGroup)
	{
		PrepareStrategyForInvitations(strategy, externalUsersList, includeAnonymousLink, emailSubject, emailBody, addToGroup);
		strategy.IsDeferred = false;
		strategy.ForInternalUsers = false;
		SPMembersCanShareUtility.ExecuteCodeWithAdditionalPermissionsIfNeeded(MembersCanShareMode, delegate
		{
			strategy.Share();
		});
	}

	private void LogUserListEmailAddressesTag(uint tagID, ULSTraceLevel logLevel, string prependMsg, string appendMsg, List<string> userList, List<string> groupList, List<string> externalUsersList, List<SPUserInfo> userInfoList, SPUserCollection resolvedUsers)
	{
		if (!ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium))
		{
			return;
		}
		if (userList != null)
		{
			ULS.SendTraceTag(tagID, ULSCat.msoulscat_WSS_General, logLevel, "{0} Internal user email addresses{1}: {2}", prependMsg, appendMsg, string.Join(";", userList.ToArray()));
		}
		if (groupList != null)
		{
			ULS.SendTraceTag(tagID, ULSCat.msoulscat_WSS_General, logLevel, "{0} Group email addresses{1}: {2}", prependMsg, appendMsg, string.Join(";", groupList.ToArray()));
		}
		if (externalUsersList != null)
		{
			ULS.SendTraceTag(tagID, ULSCat.msoulscat_WSS_General, logLevel, "{0} External email addresses{1}: {2}", prependMsg, appendMsg, string.Join(";", externalUsersList.ToArray()));
		}
		StringBuilder stringBuilder = new StringBuilder();
		if (userInfoList != null)
		{
			foreach (SPUserInfo userInfo in userInfoList)
			{
				stringBuilder.Append(userInfo.Email + ";");
			}
			ULS.SendTraceTag(tagID, ULSCat.msoulscat_WSS_General, logLevel, "{0} SPUserInfo email addresses{1}: {2}", prependMsg, appendMsg, stringBuilder.ToString());
		}
		if (resolvedUsers == null)
		{
			return;
		}
		foreach (SPUser resolvedUser in resolvedUsers)
		{
			if (SPUnifiedGroup.IsUnifiedGroup(resolvedUser))
			{
				SPReliabilityMonitorBase.WriteUsageTag(7886994u, "Share with UnifiedGroup attempt");
			}
			stringBuilder.Append(resolvedUser.Email + ";");
		}
		ULS.SendTraceTag(tagID, ULSCat.msoulscat_WSS_General, logLevel, "{0} Resolved users email addresses{1}: {2}", prependMsg, appendMsg, stringBuilder.ToString());
	}

	internal SharingResult Share(ArrayList resolvedEntities, bool sendEmail, bool includeAnonymousLink, string emailSubject, string emailBody, string roleValue, bool propagateAcl)
	{
		SelectedItemValue = roleValue;
		List<string> userList = null;
		List<string> groupList = null;
		List<string> externalUsersList = null;
		List<SPUserInfo> userInfoList = null;
		SPSharingPermissionsHelper.GetUserAndGroupInfoFromResolvedEntities(resolvedEntities, out userList, out groupList, out externalUsersList, out userInfoList);
		LogUserListEmailAddressesTag(TaggingUtilities.ReserveTag(7115266u), ULSTraceLevel.Medium, "ObjectSharingContext::BtnOK_Click:", " after SPSharingPermissionsHelper.GetUserAndGroupInfoFromResolvedEntities()", userList, groupList, externalUsersList, userInfoList, null);
		SPUserCollection sPUserCollection = InitResolvedUserCollection(userList, userInfoList);
		LogUserListEmailAddressesTag(TaggingUtilities.ReserveTag(7115267u), ULSTraceLevel.Medium, "ObjectSharingContext::BtnOK_Click:", " after InitResolvedUserCollection()", userList, null, null, userInfoList, sPUserCollection);
		bool flag = (userList != null && userList.Count > 0) || (groupList != null && groupList.Count > 0) || (userInfoList != null && userInfoList.Count > 0);
		bool flag2 = externalUsersList != null && externalUsersList.Count > 0;
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			sendEmail = flag2 || sendEmail;
		}
		SharingStrategy sharingStrategy = SharingStrategy.EstablishStrategy(Securable, TranslateUIModeToObjectType(), null, null, null, null, null, UseStandardRoles);
		if (includeAnonymousLink)
		{
			sharingStrategy.State[SharingStrategy.AnonymousLinkKey] = null;
		}
		if (flag)
		{
			try
			{
				HandleInternalUsersOrGroups(sharingStrategy, userInfoList, userList, groupList, sPUserCollection, resolvedEntities, sendEmail, emailSubject, emailBody, includeAnonymousLink, AddToGroup, propagateAcl);
			}
			catch (Exception ex)
			{
				if (ex.HResult != -2146232832)
				{
					throw;
				}
				string resourceString = GetResourceString("aclinv_ErrorMsg_TooManySubscopes");
				ULS.SendTraceTag(7115268u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "ObjectSharingContext::Share(): Sharing dialog - {0} - {1}.", resourceString, ex.Message);
				SPUtility.TransferToErrorPage(resourceString);
			}
		}
		if (flag2)
		{
			HandleExternalUsers(sharingStrategy, externalUsersList, includeAnonymousLink, emailSubject, emailBody, AddToGroup);
		}
		return GetSharingResults(sharingStrategy, flag, flag2, includeAnonymousLink, userInfoList, userList, groupList, sPUserCollection);
	}

	internal SharingResult Unshare()
	{
		SharingResult sharingResult = new SharingResult();
		if (!SPObjectSharingInformation.CanUnshareSecurableObject(Securable))
		{
			sharingResult.StatusCode = SharingOperationStatusCode.AccessDenied;
			return sharingResult;
		}
		SPListItem sPListItem = Securable as SPListItem;
		sPListItem.BreakRoleInheritance(copyRoleAssignments: true);
		RemoveAllGuestLinksIfExists();
		if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
		{
			CreateOrDestroyLink(bCreate: false, readWrite: false, SPShareByLinkHelper.SharingType.Organization);
			CreateOrDestroyLink(bCreate: false, readWrite: true, SPShareByLinkHelper.SharingType.Organization);
		}
		string fullUrl = sPListItem.File.FullUrl;
		List<SPPrincipal> list = new List<SPPrincipal>();
		List<UserRoleAssignment> list2 = new List<UserRoleAssignment>();
		foreach (SPRoleAssignment roleAssignment in sPListItem.RoleAssignments)
		{
			if (!HasManagePermissions(roleAssignment))
			{
				SPPrincipal member = roleAssignment.Member;
				list.Add(member);
				list2.Add(new UserRoleAssignment(member.LoginName, Role.None));
			}
		}
		if (list2.Count > 0)
		{
			SPDocumentSharingManager.UpdateDocumentSharingInfo(fullUrl, list2, validateExistingPermissions: false, additiveMode: false, sendServerManagedNotification: false, null, includeAnonymousLinksInNotification: false);
			SPSharedWithHelper.RemovePrincipalsFromSharedWithField(base.Web, Securable, list);
		}
		sharingResult.StatusCode = SharingOperationStatusCode.CompletedSuccessfully;
		return sharingResult;
	}

	internal void RemoveAllGuestLinksIfExists()
	{
		bool flag = false;
		bool flag2 = false;
		SPListItem sPListItem = Securable as SPListItem;
		if (sPListItem.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
		{
			using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.ViewListItems | SPBasePermissions.EditListItems))
			{
				flag = SPSharingByLinkHelper.GetSharingLink(Securable, readWrite: false) != null;
				flag2 = SPSharingByLinkHelper.GetSharingLink(Securable, readWrite: true) != null;
			}
		}
		else
		{
			flag = SPSharingByLinkHelper.GetSharingLink(Securable, readWrite: false) != null;
			flag2 = SPSharingByLinkHelper.GetSharingLink(Securable, readWrite: true) != null;
		}
		if (flag)
		{
			CreateOrDestroyLink(bCreate: false, readWrite: false);
		}
		if (flag2)
		{
			CreateOrDestroyLink(bCreate: false, readWrite: true);
		}
	}

	private bool HasManagePermissions(SPRoleAssignment roleAssignment)
	{
		foreach (SPRoleDefinition roleDefinitionBinding in roleAssignment.RoleDefinitionBindings)
		{
			if ((roleDefinitionBinding.BasePermissions & SPBasePermissions.ManagePermissions) != 0)
			{
				return true;
			}
		}
		return false;
	}

	internal SharingResult ShareNoAcl(ArrayList resolvedEntities, string emailSubject, string emailBody)
	{
		List<string> userList = null;
		List<string> groupList = null;
		List<string> externalUsersList = null;
		List<SPUserInfo> userInfoList = null;
		SPSharingPermissionsHelper.GetUserAndGroupInfoFromResolvedEntities(resolvedEntities, out userList, out groupList, out externalUsersList, out userInfoList);
		LogUserListEmailAddressesTag(TaggingUtilities.ReserveTag(7639619u), ULSTraceLevel.Medium, "ObjectSharingContext::ShareNoAcl:", " after SPSharingPermissionsHelper.GetUserAndGroupInfoFromResolvedEntities()", userList, groupList, externalUsersList, userInfoList, null);
		SPUserCollection sPUserCollection = InitResolvedUserCollection(userList, userInfoList);
		LogUserListEmailAddressesTag(TaggingUtilities.ReserveTag(7639620u), ULSTraceLevel.Medium, "ObjectSharingContext::ShareNoAcl:", " after InitResolvedUserCollection()", userList, null, null, userInfoList, sPUserCollection);
		bool flag = (userList != null && userList.Count > 0) || (groupList != null && groupList.Count > 0) || (userInfoList != null && userInfoList.Count > 0);
		bool flag2 = externalUsersList != null && externalUsersList.Count > 0;
		if (flag)
		{
			HandleNoAclEmailOnlySharing(userInfoList, userList, groupList, sPUserCollection, resolvedEntities, emailSubject, emailBody);
		}
		if (flag2)
		{
			string text = SPResource.GetString(CultureInfo.CurrentUICulture, "EmailRecipientExternalUser");
			ULS.SendTraceTag(7639621u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, text);
			throw new InvalidOperationException(text);
		}
		SharingResult sharingResult = new SharingResult();
		List<UserSharingResult> list = new List<UserSharingResult>();
		foreach (SPUser item in sPUserCollection)
		{
			UserSharingResult userSharingResult = new UserSharingResult();
			userSharingResult.DisplayName = item.Name;
			userSharingResult.Email = item.Email;
			userSharingResult.User = item.LoginName;
			userSharingResult.IsUserKnown = true;
			list.Add(userSharingResult);
		}
		sharingResult.UniquelyPermissionedUsers = list;
		return sharingResult;
	}

	internal static ObjectSharingContext GetDisplayInfo(HttpContext context, string url, int groupId, bool isMobileView)
	{
		ObjectSharingContext objectSharingContext = new ObjectSharingContext(SharingInput.CreateSharingInput(context, url, groupId, useSimplifiedRoles: false));
		objectSharingContext.ProcessOnLoad();
		objectSharingContext.Initialize();
		return objectSharingContext;
	}
}
