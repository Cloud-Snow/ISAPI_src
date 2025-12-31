using System;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

internal class SPSocialAppPermission
{
	private const string res_ScopeTenantDisplayName = "$Resources:osrvcore,SocialDataStoreScopeTenantDisplayName";

	private const string res_ScopeListSocialDisplayName = "$Resources:osrvcore,SocialDataStoreScopeSocialListDisplayName";

	private const string res_ScopeListPubFeedDisplayName = "$Resources:osrvcore,SocialDataStoreScopePubFeedListDisplayName";

	private const string res_ScopeSocialTrimmingDisplayName = "$Resources:osrvcore,PermissionScopeSocialTrimmingDisplayName";

	private Microsoft.Office.Server.UserProfiles.SocialPermissionScope m_permission;

	private string m_displayName;

	private SPAppPrincipalPermissionKind m_permissionKind;

	public string DisplayName => m_displayName;

	public SPAppPrincipalPermissionKind PermissionKind => m_permissionKind;

	internal Microsoft.Office.Server.UserProfiles.SocialPermissionScope PermissionScope => m_permission;

	private static string GetScopeResourceString(Microsoft.Office.Server.UserProfiles.SocialPermissionScope scope)
	{
		return scope switch
		{
			Microsoft.Office.Server.UserProfiles.SocialPermissionScope.Tenant => "$Resources:osrvcore,SocialDataStoreScopeTenantDisplayName", 
			Microsoft.Office.Server.UserProfiles.SocialPermissionScope.Microfeed => "$Resources:osrvcore,SocialDataStoreScopePubFeedListDisplayName", 
			Microsoft.Office.Server.UserProfiles.SocialPermissionScope.Core => "$Resources:osrvcore,SocialDataStoreScopeSocialListDisplayName", 
			Microsoft.Office.Server.UserProfiles.SocialPermissionScope.SocialTrimming => "$Resources:osrvcore,PermissionScopeSocialTrimmingDisplayName", 
			_ => throw new ArgumentOutOfRangeException("scope"), 
		};
	}

	protected SPSocialAppPermission(Microsoft.Office.Server.UserProfiles.SocialPermissionScope permission, string displayName, SPAppPrincipalPermissionKind permissionKind)
	{
		m_permission = permission;
		m_displayName = displayName;
		m_permissionKind = permissionKind;
	}

	public void Grant(SPWeb web, SPAppPrincipalPermissionsManager mgr, SPAppPrincipal appPrincipal, SPAppPermissionRequestContext context)
	{
		switch (m_permission)
		{
		case Microsoft.Office.Server.UserProfiles.SocialPermissionScope.Tenant:
		{
			int num2 = (int)(m_permissionKind & (SPAppPrincipalPermissionKind)65535);
			if (context != null)
			{
				context.SetTenantScopedPermissions(BitConverter.GetBytes(num2));
				break;
			}
			SPAppPrincipalPermissionKind permission2 = (SPAppPrincipalPermissionKind)num2;
			mgr.AddSiteSubscriptionPermission(appPrincipal, new Guid("fcaec196-a98c-4f8f-b60f-e1a82272a6d2"), permission2);
			break;
		}
		case Microsoft.Office.Server.UserProfiles.SocialPermissionScope.SocialTrimming:
		{
			int num = (int)(m_permissionKind & (SPAppPrincipalPermissionKind)65535);
			SPAppPrincipalPermissionKind permission = (SPAppPrincipalPermissionKind)num;
			mgr.AddSiteSubscriptionPermission(appPrincipal, new Guid("17a6290f-30a3-49fd-8b2b-5f4da225c424"), permission);
			break;
		}
		case Microsoft.Office.Server.UserProfiles.SocialPermissionScope.Core:
		{
			using Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = new Microsoft.Office.Server.UserProfiles.SPSocialDataStore(web);
			sPSocialDataStore.ThrowIfListIsNull();
			GrantToList(sPSocialDataStore.List, mgr, appPrincipal);
			break;
		}
		case Microsoft.Office.Server.UserProfiles.SocialPermissionScope.Microfeed:
		{
			SPList publishedFeedListHelper = MBUtilities.GetPublishedFeedListHelper(web);
			GrantToList(publishedFeedListHelper, mgr, appPrincipal);
			break;
		}
		}
	}

	private void GrantToList(SPList list, SPAppPrincipalPermissionsManager mgr, SPAppPrincipal appPrincipal)
	{
		mgr.AddAppPrincipalToList(appPrincipal, list, m_permissionKind);
	}

	public static Microsoft.Office.Server.UserProfiles.SPSocialAppPermission Create(string scope, SPAppPrincipalPermissionKind permissionKind)
	{
		Microsoft.Office.Server.UserProfiles.SocialPermissionScope permissionScope = Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.GetPermissionScope(scope);
		if (permissionScope != Microsoft.Office.Server.UserProfiles.SocialPermissionScope.Invalid)
		{
			string scopeResourceString = GetScopeResourceString(permissionScope);
			return new Microsoft.Office.Server.UserProfiles.SPSocialAppPermission(permissionScope, scopeResourceString, permissionKind);
		}
		return null;
	}

	public static bool CanHandle(string scope)
	{
		return string.Equals(scope, "http://sharepoint/social/tenant", StringComparison.OrdinalIgnoreCase) || string.Equals(scope, "http://sharepoint/social/core", StringComparison.OrdinalIgnoreCase) || string.Equals(scope, "http://sharepoint/social/microfeed", StringComparison.OrdinalIgnoreCase) || string.Equals(scope, "http://sharepoint/social/trimming", StringComparison.OrdinalIgnoreCase);
	}
}
