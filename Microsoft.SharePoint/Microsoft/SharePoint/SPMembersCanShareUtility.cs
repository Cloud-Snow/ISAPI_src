using System;
using System.Collections.Generic;
using System.Web;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal static class SPMembersCanShareUtility
{
	internal static void ExecuteCodeWithAdditionalPermissionsIfNeeded(bool MembersCanShareMode, Action doAction)
	{
		if (MembersCanShareMode)
		{
			using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
			{
				doAction();
				return;
			}
		}
		doAction();
	}

	internal static T ExecuteCodeWithAdditionalPermissionsIfNeeded<T>(bool MembersCanShareMode, Func<T> doFunction)
	{
		if (MembersCanShareMode)
		{
			using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
			{
				return doFunction();
			}
		}
		return doFunction();
	}

	internal static bool CanMembersShareDocuments(SPStandardRoleInformation standardRoles, SPUser member, SPListItem document)
	{
		if (document != null && standardRoles.HasStandardRoles && standardRoles.Editor != null)
		{
			return SPUtility.DoesUserHavePermissions(member, standardRoles.Editor.BasePermissions, document);
		}
		return false;
	}

	internal static bool TryGetDefaultGroup(SPWeb web, string groupKey, out SPGroup memberGroup)
	{
		memberGroup = null;
		if (web == null)
		{
			return false;
		}
		Dictionary<int, bool> referencedGroupsDictionary = GetReferencedGroupsDictionary(web.RoleAssignments.Groups);
		string strId = web.AllProperties[groupKey] as string;
		int groupId = -1;
		if (TryGetGroupIdFromStr(strId, referencedGroupsDictionary, out groupId))
		{
			memberGroup = web.RoleAssignments.Groups.GetByIDNoThrow(groupId);
		}
		if (memberGroup != null)
		{
			return true;
		}
		return false;
	}

	internal static bool TryGetDefaultMemberGroup(SPWeb web, out SPGroup memberGroup)
	{
		return TryGetDefaultGroup(web, "vti_associatemembergroup", out memberGroup);
	}

	internal static bool TryGetGroupIdFromStr(string strId, Dictionary<int, bool> referencedGroupDict, out int groupId)
	{
		groupId = -1;
		bool result = false;
		if (!string.IsNullOrEmpty(strId) && int.TryParse(strId, out groupId))
		{
			if (groupId > 0 && referencedGroupDict.ContainsKey(groupId))
			{
				result = true;
			}
			else
			{
				result = false;
				groupId = -1;
			}
		}
		return result;
	}

	internal static bool CanMembersShareWebs(SPWeb web)
	{
		TryGetDefaultMemberGroup(web, out var memberGroup);
		if (memberGroup != null)
		{
			if (memberGroup.AllowMembersEditMembership)
			{
				return memberGroup.ContainsCurrentUser;
			}
			return false;
		}
		return false;
	}

	internal static Dictionary<int, bool> GetReferencedGroupsDictionary(SPGroupCollection groupColl)
	{
		Dictionary<int, bool> dictionary = new Dictionary<int, bool>();
		foreach (SPGroup item in groupColl)
		{
			if (!item.Hidden)
			{
				dictionary[item.ID] = true;
			}
		}
		return dictionary;
	}

	internal static SPUser EnsureUser(SPWeb web)
	{
		string name = HttpContext.Current.User.Identity.Name;
		return EnsureUser(web, name);
	}

	internal static SPUser EnsureUser(SPWeb web, string logonName)
	{
		if (SPUtility.IsClaimsAuthOperation(web, web.Site.WebApplication, SPPrincipalType.User))
		{
			SPClaimProviderManager local = SPClaimProviderManager.Local;
			if (local != null)
			{
				string userIdentifierEncodedClaim = local.GetUserIdentifierEncodedClaim(HttpContext.Current.User.Identity);
				logonName = local.DecodeClaim(userIdentifierEncodedClaim).Value;
			}
		}
		return web.EnsureUser(logonName);
	}
}
