using System.Collections.Generic;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Sharing;

internal class DocumentSharingKnownPrincipal : DocumentSharingPrincipal
{
	internal static int unresolvedPrincipalId = -1;

	private SPPrincipalInfo m_principalInfo;

	private SPPrincipal m_spPrincipal;

	private SPRoleDefinition m_spRoleDefinition;

	private string m_principalLoginName;

	private SPRoleAssignment m_principalRoleAssignment;

	private bool m_principalIsGroup;

	private bool m_validateExistingPermissions;

	public override UserSharingResult SharingResult => m_userSharingResult;

	public override string LoginName => m_principalLoginName;

	public SPRoleDefinition RoleDefinition => m_spRoleDefinition;

	public SPRoleAssignment RoleAssigment => m_principalRoleAssignment;

	internal bool IsIntendedForRemoval
	{
		get
		{
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU26))
			{
				if (base.SharingRole == Role.None)
				{
					return RoleDefinition == null;
				}
				return false;
			}
			return base.SharingRole == Role.None;
		}
	}

	public bool IsGroup => m_principalIsGroup;

	public bool ValidateExistingPermissions => m_validateExistingPermissions;

	internal SPPrincipal SpPrincipal
	{
		get
		{
			return m_spPrincipal;
		}
		private set
		{
			if (value != null && value != m_spPrincipal)
			{
				m_spPrincipal = value;
				SetDerivedProperties(new SPRoleAssignment(SpPrincipal), SpPrincipal.LoginName, SpPrincipal is SPGroup);
			}
			else if (value == null && value != m_spPrincipal)
			{
				m_spPrincipal = null;
				SetDerivedProperties(null, null, isGroup: false);
			}
		}
	}

	internal SPPrincipalInfo PrincipalInfo
	{
		get
		{
			return m_principalInfo;
		}
		private set
		{
			if (value != null && value != m_principalInfo)
			{
				m_principalInfo = value;
				SetDerivedProperties(new SPRoleAssignment(PrincipalInfo.LoginName, PrincipalInfo.Email, PrincipalInfo.DisplayName, null), PrincipalInfo.LoginName, PrincipalInfo.IsSharePointGroup);
			}
			else if (value == null && value != PrincipalInfo)
			{
				SetDerivedProperties(null, null, isGroup: false);
			}
		}
	}

	public DocumentSharingKnownPrincipal(SPPrincipalInfo principalInfo, bool validateExistingPermissions, Role role, UserSharingResult userSharingResult)
		: base(role, userSharingResult)
	{
		SpPrincipal = null;
		PrincipalInfo = principalInfo;
		m_validateExistingPermissions = validateExistingPermissions;
	}

	public DocumentSharingKnownPrincipal(string principalLoginName, bool principalIsGroup, bool validateExistingPermissions, SPRoleDefinition principalRoleDefinition, SPRoleAssignment principalRoleAssignment)
		: base(Role.None, new UserSharingResult())
	{
		PrincipalInfo = null;
		SpPrincipal = null;
		m_spRoleDefinition = principalRoleDefinition;
		m_validateExistingPermissions = validateExistingPermissions;
		SetDerivedProperties(principalRoleAssignment, principalLoginName, principalIsGroup);
	}

	internal override void SetupEmailNotification(List<SPUser> editUsers, List<SPUser> viewUsers, List<string> externalLoginsForView, List<string> externalLoginsForEdit)
	{
		if (SpPrincipal is SPUser item)
		{
			if (base.SharingRole == Role.View)
			{
				viewUsers.Add(item);
			}
			else if (base.SharingRole == Role.Edit || base.SharingRole == Role.Owner)
			{
				editUsers.Add(item);
			}
		}
	}

	internal void InitializeSecondPhase(SPPrincipal principal, SPRoleDefinition spRoleDefinition)
	{
		SpPrincipal = principal;
		m_spRoleDefinition = spRoleDefinition;
	}

	private void SetDerivedProperties(SPRoleAssignment roleAssignment, string loginName, bool isGroup)
	{
		m_principalRoleAssignment = roleAssignment;
		m_principalLoginName = loginName;
		m_principalIsGroup = isGroup;
	}
}
