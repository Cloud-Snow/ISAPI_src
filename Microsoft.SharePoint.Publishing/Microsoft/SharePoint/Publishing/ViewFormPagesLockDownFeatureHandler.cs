using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class ViewFormPagesLockDownFeatureHandler : SPFeatureReceiver
{
	internal const string ViewFormPagesAnonymousStateKey = "vti_cmsviewformpagesanonstate";

	public override void FeatureActivated(SPFeatureReceiverProperties receiverProperties)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature, "receiverProperties.Feature");
		ULS.SendTraceTag(946305647u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "ViewFormPagesLockDown Feature activation event handled.");
		try
		{
			SPSite site = receiverProperties.Feature.Parent as SPSite;
			LockDownViewFormPages(site, lockDown: true);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946305648u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "ViewFormPagesLockDown Feature activation failed. Exception: {0}.", ex.ToString());
			throw;
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties receiverProperties)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature, "receiverProperties.Feature");
		ULS.SendTraceTag(946305649u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "ViewFormPagesLockDown Feature deactivation event handled.");
		try
		{
			SPSite site = receiverProperties.Feature.Parent as SPSite;
			LockDownViewFormPages(site, lockDown: false);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946305650u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "ViewFormPagesLockDown Feature activation failed. Exception: {0}.", ex.ToString());
			throw;
		}
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(946305651u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "ViewFormPagesLockDown features installing.");
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(946305652u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "ViewFormPagesLockDown features uninstalling.");
	}

	internal static void StoreViewFormPagesAnonymousState(SPWeb rootWeb, SPBasePermissions permissions)
	{
		ULS.SendTraceTag(6607197u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Storing ViewFormPages anonymous permission state: '{0}'", permissions & SPBasePermissions.ViewFormPages);
		rootWeb.Properties["vti_cmsviewformpagesanonstate"] = (permissions & SPBasePermissions.ViewFormPages).Equals(SPBasePermissions.ViewFormPages).ToString();
		rootWeb.Properties.Update();
	}

	internal static SPBasePermissions ViewFormPagesAnonymousPermission(SPWeb rootWeb)
	{
		if (!rootWeb.Properties.ContainsKey("vti_cmsviewformpagesanonstate"))
		{
			return SPBasePermissions.ViewFormPages;
		}
		bool result = false;
		if (bool.TryParse(rootWeb.Properties["vti_cmsviewformpagesanonstate"], out result) && result)
		{
			return SPBasePermissions.ViewFormPages;
		}
		return SPBasePermissions.EmptyMask;
	}

	internal static void LockDownViewFormPages(SPSite site, bool lockDown)
	{
		CmsSecurityUtilities.RunWithWebCulture(site.RootWeb, delegate
		{
			CommonUtilities.ConfirmNotCentralAdminWebApp(site.RootWeb);
			SPRoleDefinitionCollection roleDefinitions = site.RootWeb.RoleDefinitions;
			SPRoleDefinition byType = roleDefinitions.GetByType(SPRoleType.Guest);
			if (lockDown)
			{
				ULS.SendTraceTag(946305653u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Removing ViewFormPages right from Limited Access role.");
				byType.BasePermissions &= ~SPBasePermissions.ViewFormPages;
				byType.BasePermissions &= ~SPBasePermissions.UseRemoteAPIs;
				StoreViewFormPagesAnonymousState(site.RootWeb, site.RootWeb.AnonymousPermMask64);
				site.RootWeb.AnonymousPermMask64 &= ~(SPBasePermissions.ViewFormPages | SPBasePermissions.UseRemoteAPIs);
				site.RootWeb.Update();
			}
			else
			{
				ULS.SendTraceTag(946305654u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Restoring ViewFormPages right from Limited Access role.");
				byType.BasePermissions |= SPBasePermissions.ViewFormPages;
				byType.BasePermissions |= SPBasePermissions.UseRemoteAPIs;
				site.RootWeb.AnonymousPermMask64 |= ViewFormPagesAnonymousPermission(site.RootWeb);
				site.RootWeb.Update();
			}
			byType.Update();
			ULS.SendTraceTag(946305655u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Completed modifying ViewFormPages right for Limited Access role.");
		});
	}
}
