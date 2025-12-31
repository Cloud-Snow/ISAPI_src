using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySitePersonalSiteUpgrader : MySiteUpgraderBase
{
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		SPFeature feature = properties.Feature;
		if (!(feature.Parent is SPSite sPSite))
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "FeatureIsNotSiteScope"));
		}
		base.Log.InfoTag(2455070u, "Begin Do" + upgradeActionName + "() [SPWeb Url=" + sPSite.RootWeb.Url + "]");
		switch (upgradeActionName)
		{
		case "MySite_MyTasksDashboardUpgrade":
		{
			MySitePersonalSite_MyTasksDashboardUpgrader mySitePersonalSite_MyTasksDashboardUpgrader = new MySitePersonalSite_MyTasksDashboardUpgrader();
			mySitePersonalSite_MyTasksDashboardUpgrader.MySite_MyTasksDashboardUpgrade(sPSite);
			break;
		}
		case "MySite_ContentFollowingUpgrade":
			DoMySite_ContentFollowingUpgrade(sPSite);
			break;
		case "MySite_MicroBlogCtrlUpgrade":
			DoMySite_MicroBlogCtrlUpgrade(sPSite);
			break;
		case "MySite_MicroBlogListUpgrade":
			DoMySite_MicroBlogListUpgrade(sPSite);
			break;
		case "MySite_ContentFollowingListUpgrade":
			DoMySite_ContentFollowingListUpgrade(sPSite, migrate: false);
			break;
		case "MySite_ContentFollowingListMigrate":
			DoMySite_ContentFollowingListUpgrade(sPSite, migrate: true);
			break;
		case "MySite_DeactivateFeaturesUpgrade":
			DoMySite_DeactivateFeaturesUpgrade(sPSite);
			break;
		case "MySite_SearchResultsUpgrade":
			DoMySite_SearchResultsUpgrade(sPSite);
			break;
		case "MySite_ReactivateUnifiedNavigationUpgrade":
			DoMySite_ReactivateUnifiedNavigationFeatures(sPSite);
			break;
		case "MySite_EnableShareByLink":
			DoMySite_EnableShareByLink(sPSite);
			break;
		case "MySite_MicroBlogListScopeUpgrade":
			DoMySite_MicroBlogListScopeUpgrade(sPSite);
			break;
		case "MySite_LogoUpgrade":
			DoMySite_LogoUpgrade(sPSite);
			break;
		case "MySite_DeleteOrMoveRecentNode":
			DoMySite_DeleteOrMoveRecentNode(sPSite);
			break;
		case "MySite_PersonalDoclibPermissionReset":
			base.Log.InfoTag(4536098u, "Begin DoMySite_PersonalDocLicPermissionReset() [SPWeb Url=" + sPSite.RootWeb.Url + "]");
			DoMySite_PersonalDocLicPermissionReset(sPSite);
			base.Log.InfoTag(4536099u, "End DoMySite_PersonalDocLicPermissionReset() [SPWeb Url=" + sPSite.RootWeb.Url + "]");
			break;
		case "MySite_DocumentTurnOffParserEnabledUpgrade":
			MySiteDocumentParserHelpers.MySite_DocumentTurnOffParserEnabledUpgrade(base.Log, sPSite);
			break;
		}
		base.Log.InfoTag(2455071u, "End Do" + upgradeActionName + "() [SPWeb Url=" + sPSite.RootWeb.Url + "]");
	}

	private void DoMySite_PersonalDocLicPermissionReset(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		try
		{
			SPList sPList = rootWeb.Lists.TryGetList(SPUtility.GetLocalizedString("$Resources:spscore,PersonalSiteOnet_List_PersonalDocuments;", null, rootWeb.Language));
			if (sPList == null)
			{
				base.Log.InfoTag(4536128u, "Personal doc lib doesn't exist. Potentially deleted by users at web " + rootWeb.Url);
			}
			else if (!sPList.HasUniqueRoleAssignments)
			{
				base.Log.InfoTag(4536129u, "Reset Personal Doc lib permission to be not shared from " + rootWeb.Url);
				sPList.BreakRoleInheritance(copyRoleAssignments: false);
				SPRoleAssignmentCollection roleAssignments = sPList.RoleAssignments;
				while (roleAssignments.Count > 0)
				{
					roleAssignments.Remove(0);
				}
			}
			else
			{
				base.Log.InfoTag(4536130u, "Personal Doc lib already has broken inheritance at web " + rootWeb.Url);
			}
		}
		catch (Exception ex)
		{
			base.Log.ErrorTag(4536131u, "Reset Personal Doc lib permission. Exception: " + ex.ToString());
			throw;
		}
	}

	private void DoMySite_ContentFollowingUpgrade(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb != null && rootWeb.WebTemplateId == MySiteConstants.MySitePersonalWebTemplateId)
		{
			base.Log.InfoTag(2455072u, "Begin DoMySite_ContentFollowingUpgrade() [SPWeb Url=" + rootWeb.Url + "]");
			ReactivateFeature(site.Features, MySiteConstants.MySiteContentFollowingListFeatureGuid, addIfMissing: true);
			rootWeb.Update();
			base.Log.InfoTag(2455073u, "End DoMySite_ContentFollowingUpgrade() [SPWeb Url=" + rootWeb.Url + "]");
		}
	}

	private void DoMySite_MicroBlogCtrlUpgrade(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb != null && rootWeb.WebTemplateId == MySiteConstants.MySitePersonalWebTemplateId)
		{
			base.Log.InfoTag(2455074u, "Begin MicrBlogCtrl Feature Upgrade [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
			ReactivateFeature(site.Features, MySiteConstants.MySiteMicroBlogCtrlFeatureGuid, addIfMissing: true);
			base.Log.InfoTag(2455075u, "End   MicrBlogCtrl Feature Upgrade [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
		}
	}

	private void DoMySite_MicroBlogListUpgrade(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb != null && rootWeb.WebTemplateId == MySiteConstants.MySitePersonalWebTemplateId)
		{
			base.Log.InfoTag(2455104u, "Begin MicroBlogList Feature Upgrade [SPWeb Url=" + rootWeb.Url + "]");
			ReactivateFeature(rootWeb.Features, MySiteConstants.MySiteMicroBlogListFeatureGuid, addIfMissing: true);
			base.Log.InfoTag(2455105u, "End   MicroBlogList Feature Upgrade [SPWeb Url=" + rootWeb.Url + "]");
		}
	}

	private void DoMySite_ContentFollowingListUpgrade(SPSite site, bool migrate)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			if (rootWeb.WebTemplateId != MySiteConstants.MySitePersonalWebTemplateId)
			{
				return;
			}
			string localizedString = SPUtility.GetLocalizedString("$Resources:spscore,PersonalSiteOnet_List_FollowedContent", null, rootWeb.Language);
			SPList sPList = rootWeb.Lists.TryGetList(localizedString);
			if (sPList != null)
			{
				base.Log.InfoTag(2455106u, "DoMySite_ContentFollowingListUpgrade: Found Followed Content List");
				try
				{
					SPListItemCollection items = sPList.GetItems();
					if (migrate && items.Count > 0)
					{
						base.Log.InfoTag(2455107u, "DoMySite_ContentFollowingListUpgrade: Migrating Followed Content Data (" + items.Count + " items)");
						foreach (SPListItem item in items)
						{
							using SPSocialDataStore sPSocialDataStore = new SPSocialDataStore(rootWeb);
							FollowedItem followedItem = new FollowedItem();
							SPSocialDataStore.ReadFollowedItem(item, SocialDataStoreConstants.MigrateItemViewFields, followedItem);
							followedItem.ItemType = (FollowedItemType)(int)item["Type"];
							sPSocialDataStore.Follow(followedItem, new FollowedItemData(followedItem.Data), checkLimit: false);
						}
					}
				}
				catch (Exception exception)
				{
					base.Log.InfoTag(2455108u, "DoMySite_ContentFollowingListUpgrade: Error Migrating Followed Content Data: ", exception);
				}
				base.Log.InfoTag(2455109u, "DoMySite_ContentFollowingListUpgrade: Deleting Content Following list");
				sPList.AllowDeletion = true;
				sPList.Update();
				sPList.Delete();
			}
			DeactivateFeature(rootWeb.Features, MySiteConstants.MySiteContentFollowingListFeatureGuid);
			rootWeb.Update();
			DeactivateFeature(site.Features, MySiteConstants.MySiteContentFollowingListFeatureGuid);
		}
		catch (Exception exception2)
		{
			base.Log.InfoTag(2455110u, "DoMySite_ContentFollowingListUpgrade: Unexpected error: ", exception2);
		}
	}

	private void DoMySite_DeactivateFeaturesUpgrade(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb == null || rootWeb.WebTemplateId != MySiteConstants.MySitePersonalWebTemplateId)
		{
			return;
		}
		base.Log.InfoTag(2455111u, "Begin Deactivate Features Upgrade [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
		try
		{
			DeactivateFeature(site.Features, MySiteConstants.MySiteUnifiedQuickLaunchGuid);
			base.Log.InfoTag(2455112u, "Deactivated My Site Unified Quick Launch Feature (id=" + MySiteConstants.MySiteUnifiedQuickLaunchGuid.ToString() + ") on [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
			DeactivateFeature(site.Features, MySiteConstants.MySiteMasterGuid);
			base.Log.InfoTag(2455113u, "Deactivated My Site Master Feature (id=" + MySiteConstants.MySiteMasterGuid.ToString() + ") on [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
			DeactivateFeature(site.Features, MySiteConstants.OSearchHealthReportsFeatureGuid);
			base.Log.InfoTag(2455114u, "Deactivated My Site OSearchHealthReports Feature (id=" + MySiteConstants.OSearchHealthReportsFeatureGuid.ToString() + ") on [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
		}
		catch (Exception ex)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.AppendLine("DoMySite_DeactivateFeaturesUpgrade: Unexpected error: ");
			stringBuilder.AppendLine("Exception Message: ");
			stringBuilder.Append(ex.Message);
			stringBuilder.AppendLine("Inner Exception: ");
			stringBuilder.Append(ex.InnerException);
			base.Log.ErrorTag(2455115u, stringBuilder.ToString());
		}
		finally
		{
			base.Log.InfoTag(2455116u, "End Deactivate Features Upgrade [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
		}
	}

	private void DoMySite_SearchResultsUpgrade(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb != null && rootWeb.WebTemplateId == MySiteConstants.MySitePersonalWebTemplateId)
		{
			base.Log.InfoTag(2455117u, "Begin Search Results Page Upgrade [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
			rootWeb.AllProperties["SRCH_TRAGET_RESULTS_PAGE"] = UrlUtility.EnsureTrailingSlash(SPUtility.GetLayoutsFolder(site)) + "OSSSearchResults.aspx";
			rootWeb.Update();
			base.Log.InfoTag(2455118u, "End Search Results Page Upgrade [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
		}
	}

	private void DoMySite_ReactivateUnifiedNavigationFeatures(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb != null && rootWeb.WebTemplateId == MySiteConstants.MySitePersonalWebTemplateId)
		{
			base.Log.InfoTag(2455119u, "Begin Reactivate Unified Navigation Features [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
			ReactivateFeature(rootWeb.Features, MySiteConstants.MySiteUnifiedNavigationGuid, addIfMissing: true);
			base.Log.InfoTag(2455120u, "End Reactivate Unified Navigation Features [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
		}
	}

	private void DoMySite_EnableShareByLink(SPSite site)
	{
		base.Log.InfoTag(2455121u, "DoMySite_EnableShareByLink: setting site.ShareByLinkEnabled to true");
		site.ShareByLinkEnabled = true;
	}

	private void DoMySite_MicroBlogListScopeUpgrade(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb != null && rootWeb.WebTemplateId == MySiteConstants.MySitePersonalWebTemplateId)
		{
			base.Log.InfoTag(2455122u, "Begin MicroBlogList Scope Upgrade [SPSite Url=" + site.Url + "]");
			UpgradeUtility.DeactivateFeature(base.Log, site.Features, MySiteConstants.MySiteMicroBlogListFeatureGuid);
			UpgradeUtility.ReactivateFeature(base.Log, rootWeb.Features, MySiteConstants.MySiteMicroBlogListFeatureGuid, addIfMissing: true);
			base.Log.InfoTag(2455123u, "End   MicroBlogList Scope Upgrade [SPSite Url=" + site.Url + "]");
		}
	}

	private void DoMySite_LogoUpgrade(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb == null || rootWeb.WebTemplateId != MySiteConstants.MySitePersonalWebTemplateId)
		{
			return;
		}
		base.Log.InfoTag(2455124u, "Begin My Site Logo Upgrade [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
		string siteLogoUrl = rootWeb.SiteLogoUrl;
		if (!string.IsNullOrEmpty(siteLogoUrl) && (siteLogoUrl.ToUpperInvariant().Contains("MYSITE_TITLEGRAPHIC.GIF") || siteLogoUrl.ToUpperInvariant().Contains("SITEICON.PNG")))
		{
			base.Log.InfoTag(2455125u, "Reopening web to insure it has not been changed by another process.");
			using SPWeb sPWeb = rootWeb.Site.OpenWeb();
			sPWeb.SiteLogoUrl = "";
			sPWeb.Update();
			base.Log.InfoTag(2455126u, "Updated My Site Logo URL [SPSite Url=" + site.Url + "] [WebTemplateId=" + sPWeb.WebTemplateId + "]");
		}
		base.Log.InfoTag(2455127u, "End My Site Logo Upgrade [SPSite Url=" + site.Url + "] [WebTemplateId=" + rootWeb.WebTemplateId + "]");
	}

	private void DoMySite_DeleteOrMoveRecentNode(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb == null || rootWeb.WebTemplateId != MySiteConstants.MySitePersonalWebTemplateId)
		{
			return;
		}
		base.Log.InfoTag(2486947u, "Begin DoMySite_DeleteOrMoveRecentNode: [SPSite Url=" + site.Url + "]");
		SPNavigation navigation = rootWeb.Navigation;
		SPNavigationNode sPNavigationNode = MySiteUpgraderBase.TryGetQuickLaunchNodeById(navigation, 1033);
		if (sPNavigationNode != null)
		{
			if (sPNavigationNode.Children.Count == 0)
			{
				base.Log.InfoTag(2486976u, "DoMySite_DeleteOrMoveRecentNode: QuickLanch has no elemements, removing recent node.");
				rootWeb.Navigation.QuickLaunch.Delete(sPNavigationNode);
			}
			else
			{
				base.Log.InfoTag(2486977u, "DoMySite_DeleteOrMoveRecentNode: QuickLanch has elemements, moving recent node to end.");
				sPNavigationNode.MoveToLast(rootWeb.Navigation.QuickLaunch);
			}
		}
		else
		{
			base.Log.InfoTag(2486978u, "DoMySite_DeleteOrMoveRecentNode: recent node not found.");
		}
		base.Log.InfoTag(2486979u, "End DoMySite_DeleteOrMoveRecentNode: [SPSite Url=" + site.Url + "]");
	}
}
