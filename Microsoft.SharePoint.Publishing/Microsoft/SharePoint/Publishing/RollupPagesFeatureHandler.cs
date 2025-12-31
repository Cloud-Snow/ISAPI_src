using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Publishing;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class RollupPagesFeatureHandler : SPFeatureReceiver
{
	private const string UpgradeActionRemoveObsoleteRollupPagesFeatures = "RemoveObsoleteRollupPagesFeatures";

	private const string RollupPageLayoutsFeatureId = "588B23D5-8E23-4B1B-9FE3-2F2F62965F2D";

	private const string TopicPagesFeatureId = "5EBE1445-5910-4C6E-AC27-DA2E93B60F48";

	private const string TopicPageLayoutsFeatureId = "742D4C0E-303B-41D7-8015-AAD1DFD54CBD";

	private const string TopicPageContentTypeId = "0x010100C568DB52D9D0A14D9B2FDCC96666E9F2007948130EC3DB064584E219954237AF3900D9B73C8817994A6f9AB6CC68958C5AAE";

	private const string RollupPageContentTypeId = "0x010100C568DB52D9D0A14D9B2FDCC96666E9F2007948130EC3DB064584E219954237AF3900F90C0E4ADA724E15A72BF399783D53CB";

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1435093u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RollupPages feature activation triggered");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1435094u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RollupPages feature deactivation triggered");
	}

	internal static void RemoveObsoleteRollupPageContent(SPSite site, SPLog upgradeLog)
	{
		if (PublishingSite.IsPublishingSite(site))
		{
			upgradeLog.Info("Removing obsolete RollupPage content on site collection {0}", site.Url);
			ULS.SendTraceTag(2373390u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Removing obsolete RollupPage content on site collection {0}", site.Url);
			bool flag = true;
			PublishingSite publishingSite = new PublishingSite(site);
			SPContentTypeId obsoleteContentTypeId = new SPContentTypeId("0x010100C568DB52D9D0A14D9B2FDCC96666E9F2007948130EC3DB064584E219954237AF3900D9B73C8817994A6f9AB6CC68958C5AAE");
			SPContentTypeId obsoleteContentTypeId2 = new SPContentTypeId("0x010100C568DB52D9D0A14D9B2FDCC96666E9F2007948130EC3DB064584E219954237AF3900F90C0E4ADA724E15A72BF399783D53CB");
			flag &= RemoveObsoleteContentTypeUsage(publishingSite, obsoleteContentTypeId, upgradeLog);
			flag &= RemoveObsoleteContentTypeUsage(publishingSite, obsoleteContentTypeId2, upgradeLog);
			flag &= RemoveObsoletePageLayouts(publishingSite, obsoleteContentTypeId, upgradeLog);
			flag &= RemoveObsoletePageLayouts(publishingSite, obsoleteContentTypeId2, upgradeLog);
			flag &= SafeRemoveSiteFeature(site, Guid.Parse("742D4C0E-303B-41D7-8015-AAD1DFD54CBD"), upgradeLog);
			if (flag & SafeRemoveSiteFeature(site, Guid.Parse("588B23D5-8E23-4B1B-9FE3-2F2F62965F2D"), upgradeLog))
			{
				upgradeLog.Info("Successfully removed obsolete RollupPage content on site collection {0}", site.Url);
				ULS.SendTraceTag(2373391u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Successfully removed obsolete RollupPage content on site collection {0}", site.Url);
			}
			else
			{
				upgradeLog.Info("Obsolete RollupPage content on site collection {0} is not completely removed.", site.Url);
				ULS.SendTraceTag(2373392u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Obsolete RollupPage content on site collection {0} is not completely removed.", site.Url);
			}
		}
	}

	private static bool RemoveObsoleteContentTypeUsage(PublishingSite publishingSite, SPContentTypeId obsoleteContentTypeId, SPLog upgradeLog)
	{
		bool flag = true;
		SPContentType sPContentType = publishingSite.ContentTypes[obsoleteContentTypeId];
		if (sPContentType != null)
		{
			PageLayout replacementPageLayout = GetReplacementPageLayout(publishingSite, sPContentType, upgradeLog);
			if (replacementPageLayout == null)
			{
				upgradeLog.Info("Could not get replacement page layout for obsolete content type {0} in site-collection {1}", obsoleteContentTypeId.ToString(), publishingSite.Site.Url);
				ULS.SendTraceTag(2373393u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Could not get replacement page layout for obsolete content type {0} in site-collection {1}", obsoleteContentTypeId.ToString(), publishingSite.Site.Url);
				return false;
			}
			IList<SPContentTypeUsage> usages = SPContentTypeUsage.GetUsages(sPContentType);
			foreach (SPContentTypeUsage item in usages)
			{
				if (item.IsUrlToList)
				{
					using SPWeb sPWeb = publishingSite.Site.OpenWeb(item.Url, requireExactUrl: false);
					if (PublishingWeb.IsPublishingWeb(sPWeb))
					{
						upgradeLog.Info("Removing obsolete SPWeb Features on web {0}", sPWeb.Url);
						ULS.SendTraceTag(2373394u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Removing obsolete SPWeb Features on web {0}", sPWeb.Url);
						if (replacementPageLayout != null)
						{
							PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(sPWeb);
							flag &= ReplaceObsoleteContentType(publishingWeb, sPContentType.Id, replacementPageLayout, upgradeLog);
						}
						flag &= SafeRemoveWebFeature(sPWeb, Guid.Parse("5EBE1445-5910-4C6E-AC27-DA2E93B60F48"), upgradeLog);
						sPWeb.Update();
						ULS.SendTraceTag(2373395u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Successfully removed obsolete SPWeb Features on web {0}", sPWeb.Url);
					}
					else
					{
						upgradeLog.Info("Cannot remove content type {0} from non-publishing web {0}", item.Id, sPWeb.Url);
						ULS.SendTraceTag(2373396u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Cannot remove content type {0} from non-publishing web {0}", item.Id, sPWeb.Url);
						flag = false;
					}
				}
				else
				{
					upgradeLog.Info("Usage of content type {0} is {1} which is not a list; don't know how to remove", item.Id, item.Url);
					ULS.SendTraceTag(2373397u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Usage of content type {0} is {1} which is not a list; don't know how to remove", item.Id, item.Url);
					flag = false;
				}
			}
		}
		return flag;
	}

	private static PageLayout GetReplacementPageLayout(PublishingSite publishingSite, SPContentType obsoleteContentType, SPLog upgradeLog)
	{
		PageLayoutCollection pageLayouts = publishingSite.GetPageLayouts(obsoleteContentType.Parent, excludeObsolete: true);
		if (pageLayouts.Count == 0)
		{
			pageLayouts = publishingSite.GetPageLayouts(publishingSite.ContentTypes[ContentTypeId.SearchBoundPage], excludeObsolete: true);
			if (pageLayouts.Count == 0)
			{
				pageLayouts = publishingSite.GetPageLayouts(publishingSite.ContentTypes[ContentTypeId.ArticlePage], excludeObsolete: true);
			}
		}
		if (pageLayouts.Count > 0)
		{
			return pageLayouts[0];
		}
		upgradeLog.Info("Unable to find a replacement page layout in site collection '{1}'", publishingSite.Site.Url);
		ULS.SendTraceTag(2373398u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Unable to find a replacement page layout in site collection '{1}'", publishingSite.Site.Url);
		return null;
	}

	private static bool SafeRemoveWebFeature(SPWeb web, Guid featureId, SPLog upgradeLog)
	{
		bool result = true;
		try
		{
			if (web.Features[featureId] != null)
			{
				web.Features.Remove(featureId);
			}
		}
		catch (Exception ex)
		{
			result = false;
			upgradeLog.Info("Exception while removing obsolete SPWeb feature {0} from web {1}: {2}", featureId.ToString(), web.Url, ex.ToString());
			ULS.SendTraceTag(2373399u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Exception while removing obsolete SPWeb feature {0} from web {1}: {2}", featureId.ToString(), web.Url, ex.ToString());
		}
		return result;
	}

	private static bool SafeRemoveSiteFeature(SPSite site, Guid featureId, SPLog upgradeLog)
	{
		bool result = true;
		try
		{
			if (site.Features[featureId] != null)
			{
				site.Features.Remove(featureId);
			}
		}
		catch (Exception ex)
		{
			result = false;
			upgradeLog.Info("Exception while removing obsolete SPSite feature {0} from site-collection {1}: {2}", featureId.ToString(), site.Url, ex.ToString());
			ULS.SendTraceTag(2373400u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Exception while removing obsolete SPSite feature {0} from site-collection {1}: {2}", featureId.ToString(), site.Url, ex.ToString());
		}
		return result;
	}

	private static bool ReplaceObsoleteContentType(PublishingWeb publishingWeb, SPContentTypeId obsoleteContentTypeId, PageLayout replacementPageLayout, SPLog upgradeLog)
	{
		bool succeeded = true;
		SPList pagesList = publishingWeb.PagesList;
		if (pagesList.ContentTypes[obsoleteContentTypeId] != null)
		{
			try
			{
				ContentIterator contentIterator = new ContentIterator("RollupPagesCleanupIterator");
				contentIterator.ProcessListItems(publishingWeb.PagesList, ContentIterator.ItemsOfContentTypeOrChildQuery(obsoleteContentTypeId.ToString()), fRecursive: true, delegate(SPListItemCollection items)
				{
					ContentIterator contentIterator2 = new ContentIterator("RollupPageCleanupIterator");
					contentIterator2.ProcessItems(items, fIncludeFolderItems: true, delegate(SPListItem item)
					{
						if (item.FileSystemObjectType == SPFileSystemObjectType.Folder)
						{
							IList<SPContentType> contentTypeOrder = item.Folder.ContentTypeOrder;
							SPContentType sPContentType = null;
							for (int i = 0; i < contentTypeOrder.Count; i = checked(i + 1))
							{
								sPContentType = contentTypeOrder[i];
								if (sPContentType.Id.IsChildOf(obsoleteContentTypeId))
								{
									contentTypeOrder.RemoveAt(i);
								}
							}
							CommonUtilities.SetDefaultContentType(item.Folder, replacementPageLayout.AssociatedContentTypeId);
							ULS.SendTraceTag(2373401u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Removed obsolete content type {0} from folder {1}", obsoleteContentTypeId.ToString(), item.Folder.ServerRelativeUrl);
						}
						else
						{
							PublishingPage publishingPage = PublishingPage.GetPublishingPage(item);
							succeeded &= ReplaceObsoleteContentTypeFromPublishingPage(publishingPage, replacementPageLayout, upgradeLog);
						}
					}, delegate(SPListItem item, Exception e)
					{
						succeeded = false;
						upgradeLog.Info("Exception while replacing obsolete content type {0} on list item {1} in web {2}: {3}", obsoleteContentTypeId, item.Url, publishingWeb.Web.Url, e.ToString());
						ULS.SendTraceTag(2373402u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Exception while replacing obsolete content type {0} on list item {1} in web {2}: {3}", obsoleteContentTypeId, item.Url, publishingWeb.Web.Url, e.ToString());
						return false;
					});
				}, null);
				pagesList.ContentTypes.Delete(obsoleteContentTypeId);
				ULS.SendTraceTag(2373403u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Removed obsolete content type binding '{0}' from list '{1}'", obsoleteContentTypeId.ToString(), pagesList.RootFolder.ServerRelativeUrl);
			}
			catch (SPException ex)
			{
				succeeded = false;
				upgradeLog.Info("Exception while removing obsolete content type binding '{0}' from list '{1}': {2}", obsoleteContentTypeId, pagesList.RootFolder.ServerRelativeUrl, ex.ToString());
				ULS.SendTraceTag(2373404u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Exception while removing obsolete content type binding '{0}' from list '{1}': {2}", obsoleteContentTypeId, pagesList.RootFolder.ServerRelativeUrl, ex.ToString());
			}
		}
		return succeeded;
	}

	private static bool ReplaceObsoleteContentTypeFromPublishingPage(PublishingPage page, PageLayout replacementPageLayout, SPLog upgradeLog)
	{
		if (page.ListItem.File.CheckOutType != SPFile.SPCheckOutType.None)
		{
			upgradeLog.Info("PublishingPage {0} is checked out and cannot be modified.", page.ListItem.File.ServerRelativeUrl);
			ULS.SendTraceTag(2373405u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingPage {0} is checked out and cannot be modified.", page.ListItem.File.ServerRelativeUrl);
			return false;
		}
		page.Layout = replacementPageLayout;
		page.SetContentType(replacementPageLayout.AssociatedContentTypeId);
		page.ListItem.SystemUpdate();
		ULS.SendTraceTag(2373406u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Changed content type and page layout on PublishingPage {0}", page.ListItem.File.ServerRelativeUrl);
		return true;
	}

	private static bool RemoveObsoletePageLayouts(PublishingSite publishingSite, SPContentTypeId obsoleteContentTypeId, SPLog upgradeLog)
	{
		SPList catalog = publishingSite.Site.GetCatalog(SPListTemplateType.MasterPageCatalog);
		if (catalog == null)
		{
			return true;
		}
		List<string> list = new List<string>();
		PageLayoutCollection pageLayouts = publishingSite.PageLayouts;
		foreach (PageLayout item in pageLayouts)
		{
			if (item.AssociatedContentType != null && item.AssociatedContentType.Id.IsChildOf(obsoleteContentTypeId))
			{
				SPFile file = item.File;
				if (file.CheckOutType == SPFile.SPCheckOutType.None && !file.UIVersionLabel.Equals("1.0", StringComparison.Ordinal))
				{
					list.Add(item.Name.Substring(0, checked(item.Name.Length - 5)));
					continue;
				}
				upgradeLog.Info("Obsolete page layout '{0}' in site collection '{1}' is checked out or modified; it has not been removed", item.Name, publishingSite.Site.Url);
				ULS.SendTraceTag(2373407u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Obsolete page layout '{0}' in site collection '{1}' is checked out or modified; it has not been removed", item.Name, publishingSite.Site.Url);
			}
		}
		foreach (string item2 in list)
		{
			if (pageLayouts.Contains(item2, catalog.RootFolder))
			{
				try
				{
					pageLayouts.Delete(item2, catalog.RootFolder);
					ULS.SendTraceTag(2373408u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Removed obsolete page layout '{0}' from site collection '{1}'", item2, publishingSite.Site.Url);
				}
				catch (Exception ex)
				{
					upgradeLog.Info("Exception while deleting obsolete page layout '{0}' from site collection '{1}': {2}", item2, publishingSite.Site.Url, ex.ToString());
					ULS.SendTraceTag(2373409u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Exception while deleting obsolete page layout '{0}' from site collection '{1}': {2}", item2, publishingSite.Site.Url, ex.ToString());
				}
			}
		}
		return true;
	}
}
