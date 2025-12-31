using System;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal static class SPSharingByLinkHelper
{
	internal static string EnsureSharingLink(SPSecurableObject target, bool readWrite)
	{
		return EnsureSharingLink(target, readWrite, SPShareByLinkHelper.SharingType.Default);
	}

	internal static string EnsureSharingLink(SPSecurableObject target, bool readWrite, SPShareByLinkHelper.SharingType type)
	{
		return EnsureSharingLink(target, readWrite, type, null);
	}

	internal static string EnsureSharingLink(SPSecurableObject target, bool readWrite, DateTime? expiration)
	{
		return EnsureSharingLink(target, readWrite, SPShareByLinkHelper.SharingType.Default, expiration);
	}

	internal static string EnsureSharingLink(SPSecurableObject target, bool readWrite, SPShareByLinkHelper.SharingType type, DateTime? expiration)
	{
		string result = null;
		if (target is SPListItem sPListItem)
		{
			ISPShareableByLinkObject iSPShareableByLinkObject = SPShareByLinkHelper.GetISPShareableByLinkObject(sPListItem);
			if (iSPShareableByLinkObject != null)
			{
				SPSite site = sPListItem.Web.Site;
				if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
				{
					if (type == SPShareByLinkHelper.SharingType.Organization || SPCollaborationTypesHelper.IsShareByLinkUIEnabledOnSiteSubscription(site.SiteSubscription, site))
					{
						result = iSPShareableByLinkObject.ShareByLink(readWrite, type, expiration);
					}
				}
				else if (SPCollaborationTypesHelper.IsShareByLinkUIEnabledOnSiteSubscription(site.SiteSubscription, site))
				{
					result = iSPShareableByLinkObject.ShareByLink(readWrite);
				}
			}
		}
		return result;
	}

	internal static string GetSharingLink(SPSecurableObject target, bool readWrite)
	{
		return GetSharingLink(target, readWrite, null);
	}

	internal static string GetSharingLink(SPSecurableObject target, bool readWrite, SPRoleAssignmentCollection roleAssignments)
	{
		return GetSharingLink(target, readWrite, roleAssignments, SPShareByLinkHelper.SharingType.Default);
	}

	internal static string GetSharingLink(SPSecurableObject target, bool readWrite, SPRoleAssignmentCollection roleAssignments, SPShareByLinkHelper.SharingType type)
	{
		string result = null;
		if (target is SPListItem sPListItem)
		{
			ISPShareableByLinkObject iSPShareableByLinkObject = SPShareByLinkHelper.GetISPShareableByLinkObject(sPListItem);
			if (iSPShareableByLinkObject != null && iSPShareableByLinkObject.CanGetSharingLink(readWrite, type))
			{
				SPSite site = sPListItem.Web.Site;
				if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
				{
					if (type == SPShareByLinkHelper.SharingType.Organization || SPCollaborationTypesHelper.IsShareByLinkUIEnabledOnSiteSubscription(site.SiteSubscription, site))
					{
						result = iSPShareableByLinkObject.GetSharingLink(readWrite, type, roleAssignments);
					}
				}
				else if (SPCollaborationTypesHelper.IsShareByLinkUIEnabledOnSiteSubscription(site.SiteSubscription, site))
				{
					result = iSPShareableByLinkObject.GetSharingLink(readWrite, roleAssignments);
				}
			}
		}
		return result;
	}

	internal static void DestroySharingLink(SPSecurableObject target, bool readWrite)
	{
		DestroySharingLink(target, readWrite, SPShareByLinkHelper.SharingType.Default);
	}

	internal static void DestroySharingLink(SPSecurableObject target, bool readWrite, SPShareByLinkHelper.SharingType type)
	{
		if (!(target is SPListItem sPListItem))
		{
			return;
		}
		ISPShareableByLinkObject iSPShareableByLinkObject = SPShareByLinkHelper.GetISPShareableByLinkObject(sPListItem);
		if (iSPShareableByLinkObject == null)
		{
			return;
		}
		SPSite site = sPListItem.Web.Site;
		if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CompanyWideSharingLinks))
		{
			if (type == SPShareByLinkHelper.SharingType.Organization || SPCollaborationTypesHelper.IsShareByLinkUIEnabledOnSiteSubscription(site.SiteSubscription, site))
			{
				iSPShareableByLinkObject.UnshareLink(readWrite, type);
			}
		}
		else if (SPCollaborationTypesHelper.IsShareByLinkUIEnabledOnSiteSubscription(site.SiteSubscription, site))
		{
			iSPShareableByLinkObject.UnshareLink(readWrite);
		}
	}

	internal static AnonymousLinkType GetAnonymousLinkTypeFromPermissionsRequested(SPSecurableObject target, SPGroup group, SPRoleDefinition role, bool useStandardRolesIfAvailable)
	{
		AnonymousLinkType anonymousLinkType = AnonymousLinkType.None;
		SPStandardRoleInformation sPStandardRoleInformation = null;
		bool flag = false;
		SPBasePermissions sPBasePermissions = SPBasePermissions.EmptyMask;
		if (group != null)
		{
			sPBasePermissions = SPSharingPermissionsHelper.GetCombinedPermissionsForPrincipal(target, group);
		}
		else if (role != null)
		{
			sPBasePermissions = role.BasePermissions;
		}
		if (useStandardRolesIfAvailable && target is SPListItem sPListItem)
		{
			sPStandardRoleInformation = SPStandardRoleInformation.GetStandardRoleDefinitions(sPListItem.Web);
		}
		if (sPStandardRoleInformation != null && sPStandardRoleInformation.HasStandardRoles)
		{
			flag = sPStandardRoleInformation.Editor != null && role.Id == sPStandardRoleInformation.Editor.Id;
		}
		else if (sPBasePermissions != SPBasePermissions.EmptyMask)
		{
			flag = SPSharingPermissionsHelper.PermissionsAreAtLeastContributorLevel(sPBasePermissions);
		}
		return (!flag) ? AnonymousLinkType.View : AnonymousLinkType.Edit;
	}
}
