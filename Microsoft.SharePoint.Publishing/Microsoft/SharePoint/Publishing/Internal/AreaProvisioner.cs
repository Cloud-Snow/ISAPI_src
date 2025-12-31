using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Mobile;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal;

internal sealed class AreaProvisioner
{
	private delegate bool GetValidValue(SPWeb web, out string value);

	private const string UrlDelimiter = ":";

	internal const string VariationGroupId = "Variation Group Id";

	internal const string PagesListEventReceiverName = "PagesListEventReceiverName";

	private const string AreaEventReceiverName = "AreaEventReceiver";

	private SPWeb currentWeb;

	private SPWeb rootWeb;

	private PublishingWeb ancestorArea;

	private ParentWebPool parentWebPool = new ParentWebPool();

	private bool ancestorAreaInitialized;

	private string chromeUrl = "";

	private string pagesListUrl = "";

	private string welcomePageUrl = "";

	private string availableWebTemplates = "";

	private string availablePageLayouts = "";

	private string defaultPageLayout = "";

	private string newPageUrlToken = "";

	private string alternateCssUrl = "";

	private string themedCssFolderUrl = "";

	private ProvisioningHelper.VersioningSettings versioningOnPages;

	private ProvisioningHelper.VersioningSettings versioningOnDocuments;

	private ProvisioningHelper.VersioningSettings versioningOnImages;

	private bool enableModerationOnPages = true;

	private bool enableModerationOnDocuments = true;

	private bool enableModerationOnImages = true;

	private bool enableApprovalWorkflowOnPages;

	private bool enableApprovalWorkflowOnDocuments;

	private bool enableApprovalWorkflowOnImages;

	private bool requireCheckoutOnPages = true;

	private bool requireCheckoutOnDocuments = true;

	private bool requireCheckoutOnImages = true;

	private bool enableSchedulingOnPages;

	private bool enableSchedulingOnDocuments;

	private bool enableSchedulingOnImages;

	private bool migrationOverride;

	private bool allowSpacesInNewPageName;

	private Guid pagesListId;

	private Guid imagesListId;

	private Guid documentsListId;

	internal AreaProvisioner(SPWeb web, string chromeUrl, string pagesListUrl, string welcomePageUrl, string availableWebTemplates, string availablePageLayouts, string defaultPageLayout, string newPageUrlToken, string themedCssFolderUrl, string alternateCssUrl, ProvisioningHelper.VersioningSettings versioningOnPages, ProvisioningHelper.VersioningSettings versioningOnDocuments, ProvisioningHelper.VersioningSettings versioningOnImages, bool enableModerationOnPages, bool enableModerationOnDocuments, bool enableModerationOnImages, bool enableApprovalWorkflowOnPages, bool enableApprovalWorkflowOnDocuments, bool enableApprovalWorkflowOnImages, bool requireCheckoutOnPages, bool requireCheckoutOnDocuments, bool requireCheckoutOnImages, bool enableSchedulingOnPages, bool enableSchedulingOnDocuments, bool enableSchedulingOnImages, bool allowSpacesInNewPageName)
	{
		CommonUtilities.ConfirmNotNull(web, "web");
		currentWeb = web;
		rootWeb = web.Site.RootWeb;
		this.chromeUrl = chromeUrl;
		this.pagesListUrl = (string.IsNullOrEmpty(pagesListUrl) ? PageUtility.DefaultPagesListName : pagesListUrl);
		this.welcomePageUrl = welcomePageUrl;
		this.availableWebTemplates = availableWebTemplates;
		this.availablePageLayouts = availablePageLayouts;
		this.defaultPageLayout = defaultPageLayout;
		this.newPageUrlToken = newPageUrlToken;
		this.alternateCssUrl = alternateCssUrl;
		this.themedCssFolderUrl = themedCssFolderUrl;
		this.versioningOnPages = versioningOnPages;
		this.versioningOnDocuments = versioningOnDocuments;
		this.versioningOnImages = versioningOnImages;
		this.enableModerationOnPages = enableModerationOnPages;
		this.enableModerationOnDocuments = enableModerationOnDocuments;
		this.enableModerationOnImages = enableModerationOnImages;
		this.requireCheckoutOnPages = requireCheckoutOnPages;
		this.requireCheckoutOnDocuments = requireCheckoutOnDocuments;
		this.requireCheckoutOnImages = requireCheckoutOnImages;
		this.enableSchedulingOnPages = enableSchedulingOnPages;
		this.enableSchedulingOnDocuments = enableSchedulingOnDocuments;
		this.enableSchedulingOnImages = enableSchedulingOnImages;
		this.allowSpacesInNewPageName = allowSpacesInNewPageName;
		if (enableApprovalWorkflowOnPages || enableApprovalWorkflowOnDocuments || enableApprovalWorkflowOnImages)
		{
			ULS.SendTraceTag(947155827u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "ApprovalWorkflowCheck: Publishing feature is being activated on web {0} with enableApprovalWorkflowOnPages == {1}, enableApprovalWorkflowOnDocuments = {2}, enableApprovalWorkflowOnImages = {3}.  Checking to see if the required WSS features are activated.", web.ServerRelativeUrl, enableApprovalWorkflowOnPages.ToString(), enableApprovalWorkflowOnDocuments.ToString(), enableApprovalWorkflowOnImages.ToString());
			if (!ProvisioningHelper.IsWorkflowActive(currentWeb.Site))
			{
				ULS.SendTraceTag(947155828u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "ApprovalWorkflowCheck: Workflow features are not active on web {0}. Disabling approval workflow(s).", web.ServerRelativeUrl);
				return;
			}
			ULS.SendTraceTag(947155829u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "ApprovalWorkflowCheck: All the Workflow features are active on web {0}. Enabling approval workflow(s).", web.ServerRelativeUrl);
			this.enableApprovalWorkflowOnPages = enableApprovalWorkflowOnPages;
			this.enableApprovalWorkflowOnDocuments = enableApprovalWorkflowOnDocuments;
			this.enableApprovalWorkflowOnImages = enableApprovalWorkflowOnImages;
		}
	}

	internal void Provision()
	{
		ULS.SendTraceTag(947155830u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "AreaProvisioner.Provision() called with with chromeUrl = '{0}', welcomePageUrl = '{1}', availableWebTemplates = '{2}', availablePageLayouts = '{3}', defaultPageLayout = '{4}', newPageUrlToken = '{5}', themedCssFolderUrl = {6}, alternateCssUrl == {7}, versioningOnPages = {8}, versioningOnDocuments = {9}, versioningOnImages = {10}, enableModerationOnPages = {11}, enableModerationOnDocuments = {12}, enableModerationOnImages = {13}, enableApprovalWorkflowOnPages = {14}, enableApprovalWorkflowOnDocuments = {15}, enableApprovalWorkflowOnImages = {16}, requireCheckoutOnPages = {17}, requireCheckoutOnDocuments = {18}, requireCheckoutOnImages = {19}, enableSchedulingOnPages = {20}, enableSchedulingOnDocuments = {21}, enableSchedulingOnImages = {22}, allowSpacesInNewPageName = {23}.", (chromeUrl == null) ? "null" : chromeUrl, (welcomePageUrl == null) ? "null" : welcomePageUrl, (availableWebTemplates == null) ? "null" : availableWebTemplates, (availablePageLayouts == null) ? "null" : availablePageLayouts, (defaultPageLayout == null) ? "null" : defaultPageLayout, (newPageUrlToken == null) ? "null" : newPageUrlToken, (themedCssFolderUrl == null) ? "null" : themedCssFolderUrl, (alternateCssUrl == null) ? "null" : alternateCssUrl, versioningOnPages.ToString(), versioningOnDocuments.ToString(), versioningOnImages.ToString(), enableModerationOnPages.ToString(), enableModerationOnDocuments.ToString(), enableModerationOnImages.ToString(), enableApprovalWorkflowOnPages.ToString(), enableApprovalWorkflowOnDocuments.ToString(), enableApprovalWorkflowOnImages.ToString(), requireCheckoutOnPages.ToString(), requireCheckoutOnDocuments.ToString(), requireCheckoutOnImages.ToString(), enableSchedulingOnPages.ToString(), enableSchedulingOnDocuments.ToString(), enableSchedulingOnImages.ToString(), allowSpacesInNewPageName.ToString());
		using (parentWebPool)
		{
			SPList approvalTaskList = ProvisioningHelper.CreateApprovalTaskList(currentWeb.Lists);
			CreatePagesDocumentLibrary(approvalTaskList);
			CreateImagesLibrary(approvalTaskList);
			CreateDocumentsDocumentLibrary(approvalTaskList);
			InitializePublishingWebDefaults();
			RegisterCPVEventsOnArea();
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(currentWeb);
			if (publishingWeb.IsMarkedAsInVariationSourceHierarchy)
			{
				ULS.SendTraceTag(946759779u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "AreaProvisioner.Provision() Creating Work Item for Variation Site Spawning, currentWeb.Url == {0}", currentWeb.Url);
				CreateVariationsForCurrentWeb();
			}
			else
			{
				ULS.SendTraceTag(947549298u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "AreaProvisioner.Provision() determined that current Web does not need Variation Spawning because current Web is not in the Variation Source Hierarchy, currentWeb.Url == {0}", currentWeb.Url);
			}
			SPList listByUrl = Store.GetListByUrl(currentWeb, pagesListUrl);
			if (listByUrl != null && !listByUrl.EnableSchemaCaching)
			{
				listByUrl.EnableSchemaCaching = true;
				listByUrl.Update();
			}
		}
	}

	internal void Provision(bool migrationOverride)
	{
		this.migrationOverride = migrationOverride;
		Provision();
	}

	internal void Unprovision()
	{
		string siteUrl = currentWeb.Site.Url;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(siteUrl, elevatedSite: true);
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(currentWeb);
			SPList globalRelationshipList = variationSettings.GlobalRelationshipList;
			VariationsCleanup.RemoveVariationArtifactsForWeb(publishingWeb, recurse: false, globalRelationshipList, cleanWebProperties: true, cleanIsSourceHierarchy: true);
		});
		ProvisioningHelper.DeleteListIfEmpty(currentWeb, "WorkflowTasks");
		ProvisioningHelper.DeleteListIfEmpty(currentWeb, "WorkflowHistory");
		if (!ProvisioningHelper.DeleteDocLibIfEmpty(currentWeb, PublishingWeb.GetPagesListName(currentWeb)))
		{
			ProvisioningHelper.DisableApprovalWorkflowOnSubmit(currentWeb, PublishingWeb.GetPagesListName(currentWeb), "__PublishingPagesApprovalWorkflowId");
		}
		if (!ProvisioningHelper.DeleteDocLibIfEmpty(currentWeb, "PublishingImages"))
		{
			ProvisioningHelper.DisableApprovalWorkflowOnSubmit(currentWeb, "PublishingImages", "__PublishingImagesApprovalWorkflowId");
		}
		if (!ProvisioningHelper.DeleteDocLibIfEmpty(currentWeb, "Documents"))
		{
			ProvisioningHelper.DisableApprovalWorkflowOnSubmit(currentWeb, "Documents", "__PublishingDocumentsApprovalWorkflowId");
		}
		PublishingWeb.RemovePublishingWebProperties(currentWeb);
	}

	internal static void AddOOTBQueries(SPList reportsList)
	{
		if (reportsList != null)
		{
			SPListItem sPListItem = reportsList.AddItem();
			if (sPListItem != null)
			{
				sPListItem[SPBuiltInFieldId.Title] = Resources.GetString(ResourceFileType.Satellite, "SmtCheckOutUser");
				sPListItem[RootProvisioner.ReportsListQueryXmlInternalName] = "<Where><Eq><FieldRef Name=\"CheckoutUser\" LookupId=\"TRUE\"/><Value Type=\"Integer\"><UserID/></Value></Eq></Where>";
				sPListItem[FieldId.Description] = Resources.GetString("SmtCheckedOutReportDescription");
				sPListItem[RootProvisioner.ReportsListTitleIdInternalName] = "SmtCheckOutUser";
				sPListItem[RootProvisioner.ReportsListDescIdInternalName] = "SmtCheckedOutReportDescription";
				sPListItem.Update();
			}
			sPListItem = reportsList.AddItem();
			if (sPListItem != null)
			{
				sPListItem[SPBuiltInFieldId.Title] = Resources.GetString(ResourceFileType.Satellite, "SmtMyDrafts");
				sPListItem[RootProvisioner.ReportsListQueryXmlInternalName] = "<Where><Eq><FieldRef Name=\"Editor\" LookupId=\"TRUE\"/><Value Type=\"Integer\"><UserID/></Value></Eq></Where>";
				sPListItem[FieldId.Description] = Resources.GetString("SmtLastModifiedReportDescription");
				sPListItem[RootProvisioner.ReportsListTitleIdInternalName] = "SmtMyDrafts";
				sPListItem[RootProvisioner.ReportsListDescIdInternalName] = "SmtLastModifiedReportDescription";
				sPListItem.Update();
			}
			sPListItem = reportsList.AddItem();
			if (sPListItem != null)
			{
				sPListItem[SPBuiltInFieldId.Title] = Resources.GetString(ResourceFileType.Satellite, "SmtMyPendingDocs");
				sPListItem[RootProvisioner.ReportsListQueryXmlInternalName] = "<Where><Eq><FieldRef ID=\"{" + SPBuiltInFieldId._ModerationStatus.ToString() + "}\"></FieldRef><Value Type=\"Number\">2</Value></Eq></Where>";
				sPListItem[FieldId.Description] = Resources.GetString("SmtPendingReportDescription");
				sPListItem[RootProvisioner.ReportsListTitleIdInternalName] = "SmtMyPendingDocs";
				sPListItem[RootProvisioner.ReportsListDescIdInternalName] = "SmtPendingReportDescription";
				sPListItem.Update();
			}
			sPListItem = reportsList.AddItem();
			if (sPListItem != null)
			{
				sPListItem[SPBuiltInFieldId.Title] = Resources.GetString(ResourceFileType.Satellite, "SmtMyPendingTasks");
				sPListItem[RootProvisioner.ReportsListQueryXmlInternalName] = "<Where><Or><Eq><FieldRef Name=\"AssignedTo\" LookupId=\"TRUE\"/><Value Type=\"Integer\"><UserID /></Value></Eq><Membership Type=\"CurrentUserGroups\"><FieldRef Name=\"AssignedTo\"/></Membership></Or></Where><OrderBy><FieldRef Name=\"DueDate\"/></OrderBy>";
				sPListItem[RootProvisioner.ReportsListBaseTypeXmlInternalName] = "<Lists ServerTemplate=\"107\"/>";
				sPListItem[FieldId.Description] = Resources.GetString("SmtMyTasksReportDescription");
				sPListItem[RootProvisioner.ReportsListTitleIdInternalName] = "SmtMyPendingTasks";
				sPListItem[RootProvisioner.ReportsListDescIdInternalName] = "SmtMyTasksReportDescription";
				sPListItem.Update();
			}
			sPListItem = reportsList.AddItem();
			if (sPListItem != null)
			{
				sPListItem[SPBuiltInFieldId.Title] = Resources.GetString(ResourceFileType.Satellite, "SmtAllDraftDocs");
				sPListItem[RootProvisioner.ReportsListQueryXmlInternalName] = "<Where><Eq><FieldRef ID=\"{" + SPBuiltInFieldId._ModerationStatus.ToString() + "}\"></FieldRef><Value Type=\"Number\">3</Value></Eq></Where>";
				sPListItem[FieldId.Description] = Resources.GetString("SmtAllDraftsReportDescription");
				sPListItem[RootProvisioner.ReportsListTitleIdInternalName] = "SmtAllDraftDocs";
				sPListItem[RootProvisioner.ReportsListDescIdInternalName] = "SmtAllDraftsReportDescription";
				sPListItem.Update();
			}
			sPListItem = reportsList.AddItem();
			if (sPListItem != null)
			{
				sPListItem[SPBuiltInFieldId.Title] = Resources.GetString(ResourceFileType.Satellite, "SmtAllLiveDocs");
				sPListItem[RootProvisioner.ReportsListQueryXmlInternalName] = "<Where><And><Leq><FieldRef ID=\"{" + FieldId.StartDate.ToString() + "}\"></FieldRef><Value Type=\"DateTime\">[Today + 7]</Value></Leq><Geq><FieldRef ID=\"{" + FieldId.StartDate.ToString() + "}\"/><Value Type=\"DateTime\"><Today /></Value></Geq></And></Where>";
				sPListItem[FieldId.Description] = Resources.GetString("SmtLiveDocsReportDescription");
				sPListItem[RootProvisioner.ReportsListTitleIdInternalName] = "SmtAllLiveDocs";
				sPListItem[RootProvisioner.ReportsListDescIdInternalName] = "SmtLiveDocsReportDescription";
				sPListItem.Update();
			}
			sPListItem = reportsList.AddItem();
			if (sPListItem != null)
			{
				sPListItem[SPBuiltInFieldId.Title] = Resources.GetString(ResourceFileType.Satellite, "SmtAllExpireDocs");
				sPListItem[RootProvisioner.ReportsListQueryXmlInternalName] = "<Where><And><Leq><FieldRef ID=\"{" + FieldId.ExpiryDate.ToString() + "}\"></FieldRef><Value Type=\"DateTime\">[Today + 7]</Value></Leq><Geq><FieldRef ID=\"{" + FieldId.ExpiryDate.ToString() + "}\"/><Value Type=\"DateTime\"><Today /></Value></Geq></And></Where>";
				sPListItem[FieldId.Description] = Resources.GetString("SmtExpiringDocsReportDescription");
				sPListItem[RootProvisioner.ReportsListTitleIdInternalName] = "SmtAllExpireDocs";
				sPListItem[RootProvisioner.ReportsListDescIdInternalName] = "SmtExpiringDocsReportDescription";
				sPListItem.Update();
			}
		}
	}

	private PublishingWeb GetClosestAncestorPublishingWeb()
	{
		if (!ancestorAreaInitialized)
		{
			PublishingWeb publishingWeb = null;
			if (currentWeb.IsRootWeb)
			{
				publishingWeb = null;
			}
			else
			{
				SPWeb parentWeb = parentWebPool.GetParentWeb(currentWeb);
				while (parentWeb != null && !PublishingWeb.IsPublishingWeb(parentWeb))
				{
					parentWeb = parentWebPool.GetParentWeb(parentWeb);
				}
				if (parentWeb != null)
				{
					publishingWeb = PublishingWeb.GetPublishingWeb(parentWeb);
					parentWebPool.GetParentWeb(publishingWeb.Web);
				}
			}
			ancestorArea = publishingWeb;
			ancestorAreaInitialized = true;
		}
		return ancestorArea;
	}

	private void InitializePublishingWebDefaults()
	{
		try
		{
			ULS.SendTraceTag(909259618u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Start AreaProvisioner.InitializePublishingWebDefaults().");
			bool flag = false;
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(currentWeb, parentWebPool);
			SPWeb web = publishingWeb.Web;
			flag |= ProvisioningHelper.DisableSaveSiteAsTemplateOnWeb(web);
			if (publishingWeb.PagesListId != pagesListId)
			{
				publishingWeb.PagesListId = pagesListId;
				flag = true;
			}
			if (string.Compare(publishingWeb.PagesListName, pagesListUrl, StringComparison.OrdinalIgnoreCase) != 0)
			{
				publishingWeb.PagesListName = pagesListUrl;
				flag = true;
			}
			if (publishingWeb.DocumentsListId != documentsListId)
			{
				publishingWeb.DocumentsListId = documentsListId;
				flag = true;
			}
			if (publishingWeb.ImagesListId != imagesListId)
			{
				publishingWeb.ImagesListId = imagesListId;
				flag = true;
			}
			if (!PublishingWeb.ReturnIsPublishingWebProperty(currentWeb))
			{
				if (!publishingWeb.IsRoot)
				{
					if (string.IsNullOrEmpty(availablePageLayouts) && !publishingWeb.IsInheritingAvailablePageLayouts)
					{
						publishingWeb.InheritAvailablePageLayouts();
						flag = true;
					}
					if (string.IsNullOrEmpty(availableWebTemplates) && !PublishingWeb.GetIsWebInheritingAvailableWebTemplates(web))
					{
						publishingWeb.InheritAvailableWebTemplates();
					}
					if (string.IsNullOrEmpty(defaultPageLayout) && !publishingWeb.IsInheritingDefaultPageLayout)
					{
						publishingWeb.InheritDefaultPageLayout();
						flag = true;
					}
					if (string.IsNullOrEmpty(newPageUrlToken) && !publishingWeb.IsInheritingNewPageUrlToken)
					{
						publishingWeb.InheritNewPageUrlToken();
						flag = true;
					}
				}
				SetLayoutRelatedProperties(publishingWeb, ref flag);
				SetDefaultPageProperties(publishingWeb, ref flag);
				if (!string.IsNullOrEmpty(availableWebTemplates))
				{
					publishingWeb.SetAvailableWebTemplates(availableWebTemplates);
					flag = true;
				}
				if (!string.IsNullOrEmpty(availablePageLayouts))
				{
					string pageLayoutUrls = ValidateAndExpandPageLayoutsString(availablePageLayouts, new CultureInfo(Convert.ToInt32(web.Language)).Name);
					PageLayout[] pageLayoutCollectionFromStringMustCloseFileWeb = PublishingWeb.GetPageLayoutCollectionFromStringMustCloseFileWeb(pageLayoutUrls, ":".ToCharArray(), web.Site);
					publishingWeb.SetAvailablePageLayouts(pageLayoutCollectionFromStringMustCloseFileWeb, resetAllSubsitesToInherit: false);
					PageLayout[] array = pageLayoutCollectionFromStringMustCloseFileWeb;
					foreach (PageLayout pageLayout in array)
					{
						pageLayout.ListItem.Web.Close();
					}
					flag = true;
				}
				if (!string.IsNullOrEmpty(defaultPageLayout))
				{
					SPFile fileFromUrl = CommonUtilities.GetFileFromUrl(CommonUtility.ExpandUrlTokens(defaultPageLayout, web.Site.ServerRelativeUrl, web.ServerRelativeUrl, new CultureInfo(Convert.ToInt32(web.Language)).Name), web.Site);
					if (fileFromUrl != null && fileFromUrl.Exists && fileFromUrl.Item != null)
					{
						publishingWeb.SetDefaultPageLayout(new PageLayout(fileFromUrl.Item), resetAllSubsitesToInherit: false);
						flag = true;
						fileFromUrl.Item.Web.Close();
					}
				}
				else if (!publishingWeb.IsInheritingDefaultPageLayout && publishingWeb.DefaultPageLayout == null)
				{
					PageLayout[] array2 = publishingWeb.GetAvailablePageLayouts();
					if (array2.Length > 0)
					{
						publishingWeb.SetDefaultPageLayout(array2[0], resetAllSubsitesToInherit: false);
						flag = true;
					}
				}
				if (!string.IsNullOrEmpty(newPageUrlToken))
				{
					publishingWeb.SetNewPageUrlToken(newPageUrlToken, resetAllSubsitesToInherit: false);
					flag = true;
				}
				SPWeb parentWeb = parentWebPool.GetParentWeb(currentWeb);
				if (parentWeb != null)
				{
					PublishingWeb publishingWeb2 = PublishingWeb.GetPublishingWeb(parentWeb);
					if (publishingWeb2.IsMarkedAsInVariationSourceHierarchy && publishingWeb.IsInVariationSourceHierarchy)
					{
						publishingWeb.IsMarkedAsInVariationSourceHierarchy = true;
						flag = true;
						ULS.SendTraceTag(129170u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "{0} was marked as in variation source hierarchy", publishingWeb.Url);
					}
					else
					{
						ULS.SendTraceTag(129171u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "{0} was marked not as in variation source hierarchy during feature provisioning since its parent does not participate in variations or this site is the top web of the source variation.", publishingWeb.Url);
					}
				}
				if (allowSpacesInNewPageName)
				{
					publishingWeb.SetBooleanProperty("__AllowSpacesInNewPageName", newValue: true);
					flag = true;
				}
				ULS.SendTraceTag(909259619u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingWeb properties initialized to defaults.");
			}
			else
			{
				ULS.SendTraceTag(1731409006u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "PublishingFeatureActivated flag in property bag, skipping configuration of default settings.");
			}
			if (flag)
			{
				publishingWeb.updateWeb = true;
				publishingWeb.Update();
			}
			EnsureThemedStylesForNewAreaLanguages(publishingWeb);
			ULS.SendTraceTag(909259622u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "End AreaProvisioner.InitializePublishingWebDefaults().");
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946235703u, ULSCat.msoulscat_CMS_Provisioning, ex, "InitializePublishingWebDefaults failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningWebProperties", currentWeb.Url), ex);
		}
		finally
		{
			ancestorArea = null;
			ancestorAreaInitialized = false;
		}
	}

	private static bool WSSDefaultPageExists(SPWeb web)
	{
		CommonUtilities.ConfirmNotNull(web, "web");
		ULS.SendTraceTag(913275503u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Check if any WSS default page exists for this web.");
		string[] array = new string[2] { "default.aspx", "default.htm" };
		string[] array2 = array;
		foreach (string urlOfFile in array2)
		{
			SPFile sPFile;
			try
			{
				sPFile = web.Files[urlOfFile];
			}
			catch (ArgumentException)
			{
				continue;
			}
			if (sPFile != null && sPFile.Exists)
			{
				return true;
			}
		}
		return false;
	}

	private string FindValidValueToUse(PublishingWeb currenPubWeb, GetValidValue getValidValue, string defaultValue)
	{
		bool flag = false;
		string value = defaultValue;
		SPWeb parentWeb = parentWebPool.GetParentWeb(currenPubWeb.Web);
		while (parentWeb != null && !getValidValue(parentWeb, out value))
		{
			parentWeb = parentWebPool.GetParentWeb(parentWeb);
		}
		return value;
	}

	private void SetLayoutRelatedProperties(PublishingWeb area, ref bool updateRequired)
	{
		SPWeb web = area.Web;
		ULS.SendTraceTag(947155834u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "area.SetLayoutRelatedProperties() starts");
		if (Microsoft.SharePoint.Publishing.Mobile.Utilities.IsPublishingMobileFeatureEnabled(web.Site))
		{
			SaveParentWebMappingsFileForInheritance(area);
		}
		SetMasterPageProperties(area, ref updateRequired);
		string text = null;
		if (!string.IsNullOrEmpty(alternateCssUrl))
		{
			text = CommonUtility.ExpandUrlTokens(alternateCssUrl, web.Site.ServerRelativeUrl, web.ServerRelativeUrl, new CultureInfo(Convert.ToInt32(web.Language)).Name);
			if (string.Compare(area.AlternateCssUrl.Value, text, StringComparison.OrdinalIgnoreCase) != 0)
			{
				area.AlternateCssUrl.SetValue(text, forceAllSubWebInherit: false);
			}
		}
		else
		{
			area.AlternateCssUrl.SetInherit(!area.IsRoot, forceAllSubWebInherit: false, ref updateRequired);
		}
		if (!string.IsNullOrEmpty(themedCssFolderUrl))
		{
			area.ThemedCssFolderUrl.SetValue(themedCssFolderUrl, forceAllSubWebInherit: false);
		}
		else
		{
			string value = rootWeb.ThemedCssFolderUrl;
			if (string.IsNullOrEmpty(web.ThemedCssFolderUrl) || web.ThemedCssFolderUrl.Equals(value, StringComparison.OrdinalIgnoreCase))
			{
				area.ThemedCssFolderUrl.SetInherit(!area.IsRoot, forceAllSubWebInherit: false, ref updateRequired);
			}
		}
		ULS.SendTraceTag(947156018u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "area.SetLayoutRelatedProperties() ends");
	}

	private void SaveParentWebMappingsFileForInheritance(PublishingWeb area)
	{
		if (!area.IsRoot)
		{
			MasterPageMappingsFile mappingsFile = new MasterPageMappingsFile(parentWebPool.GetParentWeb(area.Web));
			if (area.CustomMasterUrl is CustomMasterUrlProperty customMasterUrlProperty)
			{
				customMasterUrlProperty.MappingsFile = mappingsFile;
			}
		}
	}

	private void SetMasterPageProperties(PublishingWeb area, ref bool updateRequired)
	{
		SPWeb web = area.Web;
		string value = CommonUtilities.ConcatUrls(web.ServerRelativeUrl, CommonUtilities.ConcatUrls("_catalogs/masterpage", "v4.master"));
		string value2 = CommonUtilities.ConcatUrls(web.Site.ServerRelativeUrl, CommonUtilities.ConcatUrls("_catalogs/masterpage", "v4.master"));
		string value3 = CommonUtilities.ConcatUrls(web.ServerRelativeUrl, CommonUtilities.ConcatUrls("_catalogs/masterpage", "seattle.master"));
		string value4 = CommonUtilities.ConcatUrls(web.Site.ServerRelativeUrl, CommonUtilities.ConcatUrls("_catalogs/masterpage", "seattle.master"));
		string value5 = rootWeb.ThemedCssFolderUrl;
		if (!area.IsRoot)
		{
			string masterUrl = rootWeb.MasterUrl;
			string value6 = CommonUtilities.ConcatUrls(web.ServerRelativeUrl, masterUrl);
			if ((string.IsNullOrEmpty(web.ThemedCssFolderUrl) || web.ThemedCssFolderUrl.Equals(value5, StringComparison.OrdinalIgnoreCase)) && (string.IsNullOrEmpty(area.MasterUrl.Value) || area.MasterUrl.Value.Equals(value, StringComparison.OrdinalIgnoreCase) || area.MasterUrl.Value.Equals(value3, StringComparison.OrdinalIgnoreCase) || area.MasterUrl.Value.Equals(masterUrl, StringComparison.OrdinalIgnoreCase) || area.MasterUrl.Value.Equals(value6, StringComparison.OrdinalIgnoreCase)))
			{
				if (!string.IsNullOrEmpty(parentWebPool.GetParentWeb(web).MasterUrl))
				{
					area.MasterUrl.SetInherit(inherit: true, forceAllSubWebInherit: false, ref updateRequired);
				}
				else
				{
					string text = FindValidValueToUse(area, delegate(SPWeb sPWeb, out string reference)
					{
						reference = sPWeb.MasterUrl;
						return !string.IsNullOrEmpty(reference);
					}, rootWeb.MasterUrl);
					if (string.Compare(area.MasterUrl.Value, text, StringComparison.OrdinalIgnoreCase) != 0)
					{
						area.MasterUrl.SetValue(text, forceAllSubWebInherit: false);
						updateRequired = false;
					}
				}
				if (string.IsNullOrEmpty(area.MasterUrl.Value) || area.MasterUrl.Value.Equals(value, StringComparison.OrdinalIgnoreCase) || area.MasterUrl.Value.Equals(value3, StringComparison.OrdinalIgnoreCase))
				{
					if (web.UIVersion == 4)
					{
						area.MasterUrl.SetValue(value2, forceAllSubWebInherit: false);
					}
					else
					{
						area.MasterUrl.SetValue(value4, forceAllSubWebInherit: false);
					}
					updateRequired = false;
				}
			}
		}
		else
		{
			area.MasterUrl.SetInherit(inherit: false, forceAllSubWebInherit: false, ref updateRequired);
		}
		ULS.SendTraceTag(1651996464u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "MasterUrl = {0}, inheriting = {1}", area.MasterUrl.Value, area.MasterUrl.IsInheriting);
		string text2 = null;
		string customMasterUrl = rootWeb.CustomMasterUrl;
		string value7 = CommonUtilities.ConcatUrls(web.ServerRelativeUrl, customMasterUrl);
		if ((string.IsNullOrEmpty(web.ThemedCssFolderUrl) || web.ThemedCssFolderUrl.Equals(value5, StringComparison.OrdinalIgnoreCase)) && (string.IsNullOrEmpty(area.CustomMasterUrl.Value) || area.CustomMasterUrl.Value.Equals(value, StringComparison.OrdinalIgnoreCase) || area.CustomMasterUrl.Value.Equals(value3, StringComparison.OrdinalIgnoreCase) || area.CustomMasterUrl.Value.Equals(customMasterUrl, StringComparison.OrdinalIgnoreCase) || area.CustomMasterUrl.Value.Equals(value7, StringComparison.OrdinalIgnoreCase)))
		{
			if (!string.IsNullOrEmpty(chromeUrl))
			{
				text2 = CommonUtility.ExpandUrlTokens(chromeUrl, web.Site.ServerRelativeUrl, web.ServerRelativeUrl, new CultureInfo(Convert.ToInt32(web.Language)).Name);
				if (!CommonUtilities.IsUrlInSite(text2, currentWeb.Site))
				{
					throw new ArgumentException(Resources.GetFormattedString("ChromeMasterUrlMustBeWithinSiteCollection", text2, currentWeb.Site.ServerRelativeUrl));
				}
				area.CustomMasterUrl.SetValue(text2, forceAllSubWebInherit: false);
				updateRequired = false;
			}
			else if (area.IsRoot && string.IsNullOrEmpty(area.CustomMasterUrl.Value))
			{
				area.CustomMasterUrl.SetValue(area.MasterUrl.Value, forceAllSubWebInherit: false);
				updateRequired = false;
			}
			else if (!area.IsRoot)
			{
				if (!string.IsNullOrEmpty(parentWebPool.GetParentWeb(web).CustomMasterUrl))
				{
					area.CustomMasterUrl.SetInherit(inherit: true, forceAllSubWebInherit: false, ref updateRequired);
				}
				else
				{
					text2 = FindValidValueToUse(area, delegate(SPWeb sPWeb, out string reference)
					{
						reference = sPWeb.CustomMasterUrl;
						return !string.IsNullOrEmpty(reference);
					}, rootWeb.CustomMasterUrl);
					if (string.Compare(area.MasterUrl.Value, text2, StringComparison.OrdinalIgnoreCase) != 0)
					{
						area.CustomMasterUrl.SetValue(text2, forceAllSubWebInherit: false);
						updateRequired = false;
					}
				}
				if (string.IsNullOrEmpty(area.CustomMasterUrl.Value) || area.CustomMasterUrl.Value.Equals(value, StringComparison.OrdinalIgnoreCase) || area.CustomMasterUrl.Value.Equals(value3, StringComparison.OrdinalIgnoreCase))
				{
					if (web.UIVersion == 4)
					{
						area.CustomMasterUrl.SetValue(value2, forceAllSubWebInherit: false);
					}
					else
					{
						area.CustomMasterUrl.SetValue(value4, forceAllSubWebInherit: false);
					}
					updateRequired = false;
				}
			}
		}
		ULS.SendTraceTag(1651996465u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "CustomMasterUrl = {0}, inheriting = {1}", area.CustomMasterUrl.Value, area.CustomMasterUrl.IsInheriting);
	}

	private void SetDefaultPageProperties(PublishingWeb area, ref bool updateRequired)
	{
		SPWeb areaWeb = area.Web;
		Guid pageLayoutUniqueId = Guid.Empty;
		bool flag = WSSDefaultPageExists(currentWeb);
		if (!string.IsNullOrEmpty(welcomePageUrl))
		{
			if (string.IsNullOrEmpty(area.DefaultPageUrl) && !flag)
			{
				ULS.SendTraceTag(876114994u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Setting welcome page to existing page based on 'WelcomePageUrl' feature parameter: {0}", welcomePageUrl);
				if (!CommonUtilities.IsValidWelcomePageUrl(welcomePageUrl))
				{
					throw new ArgumentException(Resources.GetFormattedString("WelcomePageUrlMustBeWebRelative", welcomePageUrl));
				}
				area.DefaultPageUrl = welcomePageUrl;
				updateRequired = true;
			}
			else
			{
				ULS.SendTraceTag(959723111u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "'WelcomePageUrl' feature parameter was passed in as {0}, but the PublishingWeb.DefaultPageUrl is either already set ({1}) or a WSS default page exists ({2}) so it is not being updated.", welcomePageUrl, string.IsNullOrEmpty(area.DefaultPageUrl) ? "null or empty" : area.DefaultPageUrl, flag.ToString(CultureInfo.InvariantCulture));
			}
		}
		else if (string.IsNullOrEmpty(areaWeb.RootFolder.WelcomePage) && !flag)
		{
			ULS.SendTraceTag(876114995u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Creating welcome page based on parent area or defaults.");
			Guid ancestorPubWebId = GetClosestAncestorPublishingWeb()?.Web.ID ?? Guid.Empty;
			_ = rootWeb.Site.ID;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				Guid guid = Guid.Empty;
				if (ancestorPubWebId != Guid.Empty)
				{
					using (SPSite sPSite = new SPSite(areaWeb.Site.ID))
					{
						using (SPWeb web = sPSite.OpenWeb(ancestorPubWebId))
						{
							PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
							if (publishingWeb.DefaultPage != null && publishingWeb.DefaultPage.Item != null)
							{
								using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(sPSite);
								PublishingWeb rootPublishingWeb = variationSettings.RootPublishingWeb;
								if (rootPublishingWeb != null)
								{
									guid = rootPublishingWeb.Web.ID;
								}
							}
							if (guid == Guid.Empty || guid.CompareTo(publishingWeb.Web.ID) != 0)
							{
								try
								{
									SPFile defaultPage = publishingWeb.DefaultPage;
									if (defaultPage != null && defaultPage.Exists && defaultPage.Item != null)
									{
										SPListItem item = defaultPage.Item;
										try
										{
											PublishingPage publishingPage = PublishingPage.GetPublishingPage(item);
											if (publishingPage.Layout != null)
											{
												pageLayoutUniqueId = publishingPage.Layout.ListItem.UniqueId;
											}
										}
										catch (ArgumentException)
										{
										}
									}
								}
								catch (SPException ex2)
								{
									if (ex2.ErrorCode != -2146232832)
									{
										throw;
									}
								}
								catch (ArgumentException)
								{
								}
							}
						}
						if (Guid.Empty == pageLayoutUniqueId)
						{
							ULS.SendTraceTag(913275501u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "AreaProvisioner.InitializePublishingWebDefaults(), null == pageLayout, contentTypeId = {0}", ContentTypeId.WelcomePage.ToString());
							PublishingSite publishingSite2 = new PublishingSite(sPSite);
							SPContentType contentType = CommonUtilities.GetContentType(currentWeb, ContentTypeId.WelcomePage);
							PageLayoutCollection pageLayouts = publishingSite2.GetPageLayouts(contentType, excludeObsolete: true);
							{
								foreach (PageLayout item2 in pageLayouts)
								{
									if (item2.Name == "WelcomeLinks.aspx")
									{
										pageLayoutUniqueId = item2.ListItem.UniqueId;
										break;
									}
								}
								return;
							}
						}
					}
				}
			});
		}
		PublishingSite publishingSite = new PublishingSite(rootWeb.Site);
		if (pageLayoutUniqueId != Guid.Empty)
		{
			PageLayout pageLayout = publishingSite.PageLayouts[pageLayoutUniqueId];
			CreateWelcomePage(area, pageLayout);
			updateRequired = true;
		}
	}

	private string ValidateAndExpandPageLayoutsString(string availablePageLayouts, string webLocaleName)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(availablePageLayouts, "availablePageLayouts");
		string[] array = availablePageLayouts.Split(":".ToCharArray());
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = true;
		string[] array2 = array;
		foreach (string text in array2)
		{
			if (!string.IsNullOrEmpty(text))
			{
				string text2 = CommonUtility.ExpandUrlTokens(text, currentWeb.Site.ServerRelativeUrl, currentWeb.ServerRelativeUrl, webLocaleName);
				if (!CommonUtilities.IsUrlInSite(text2, currentWeb.Site))
				{
					throw new ArgumentException(Resources.GetFormattedString("InvalidAvailablePageLayoutsString", text, text2, currentWeb.Site.ServerRelativeUrl));
				}
				if (!flag)
				{
					stringBuilder.Append(":");
				}
				stringBuilder.Append(text2);
				flag = false;
			}
		}
		return stringBuilder.ToString();
	}

	private static void CreateWelcomePage(PublishingWeb area, PageLayout pageLayout)
	{
		ULS.SendTraceTag(909259623u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Attempting to create PublishingWeb default page with page layout '{0}'", pageLayout.Name);
		PublishingPage publishingPage = area.GetPublishingPage(CommonUtilities.ConcatUrls(area.PagesListName, Resources.GetString("AreaDefaultPageName")));
		if (publishingPage == null)
		{
			publishingPage = area.AddPublishingPage(Resources.GetString("AreaDefaultPageName"), pageLayout);
			if (!string.IsNullOrEmpty(area.Title))
			{
				publishingPage.Title = area.Title;
			}
			if (area.PagesList.ForceCheckout)
			{
				publishingPage.ListItem.File.CheckIn("", (!area.PagesList.EnableMinorVersions) ? SPCheckinType.MajorCheckIn : SPCheckinType.MinorCheckIn);
			}
		}
		area.DefaultPage = publishingPage.ListItem.File;
		ULS.SendTraceTag(909259624u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingWeb default page created successfully");
	}

	private void CreateVariationsForCurrentWeb()
	{
		CommonUtilities.RunWithElevatedSiteAndWebEx(rootWeb.Site, currentWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool newUserToken)
		{
			CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(elevatedSite);
			SPWeb parentWeb = parentWebPool.GetParentWeb(currentWeb);
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(parentWeb);
			Uri uriToMatch = new Uri(cachedVariationSettings.RootPublishingWebUrl);
			if (!publishingWeb.IsSameUrl(uriToMatch) && cachedVariationSettings.EnableAutoSpawn && cachedVariationSettings.SpawnedLabels != null && cachedVariationSettings.SpawnedLabels.Count > 1)
			{
				VariationWorkItemHelper.EnqueueCreateTargetWebWorkItem(elevatedSite, elevatedWeb, VariationJobType.CreateNewSite, string.Empty, isCreateHierarchies: false, null, cachedVariationSettings);
			}
			else
			{
				ULS.SendTraceTag(947155833u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "AreaProvisioner.Provision() determinted that current Web does not need Variation Spawning because Variations EnableAutoSpawning is OFF");
			}
		});
	}

	private void CreatePagesDocumentLibrary(SPList approvalTaskList)
	{
		string text = Resources.GetString(ResourceFileType.Templates, "PagesListDisplayName");
		try
		{
			SPListCollection lists = currentWeb.Lists;
			bool newListCreated = false;
			bool updateRequired = false;
			SPList sPList = ProvisioningHelper.AddList(lists, pagesListUrl, "$Resources:cmscore,PagesListDisplayName;", "$Resources:cmscore,ListDescriptionPages;", FeatureIds.Publishing, null, PublishingTemplateType.PagesListTemplateType, out newListCreated);
			pagesListId = sPList.ID;
			ULS.SendTraceTag(879846762u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created Pages List using ListTemplate");
			if (newListCreated || migrationOverride)
			{
				if (sPList.EnableModeration != enableModerationOnPages)
				{
					sPList.EnableModeration = enableModerationOnPages;
					updateRequired = true;
				}
				ProvisioningHelper.SetVersioningOnList(sPList, versioningOnPages, ref updateRequired);
				if (sPList.ForceCheckout != requireCheckoutOnPages)
				{
					sPList.ForceCheckout = requireCheckoutOnPages;
					updateRequired = true;
				}
			}
			ProvisioningHelper.EnableMultipleContentTypesOnList(sPList, ref updateRequired);
			if (!sPList.EnableFolderCreation)
			{
				sPList.EnableFolderCreation = true;
				updateRequired = true;
			}
			if (sPList.EnableDeployWithDependentList)
			{
				sPList.EnableDeployWithDependentList = false;
				updateRequired = true;
			}
			if (sPList.AllowDeletion)
			{
				sPList.AllowDeletion = false;
				updateRequired = true;
			}
			CommonUtilities.SetIntProperty(sPList.RootFolder.Properties, "DocumentAsLink", 1);
			sPList.RootFolder.Update();
			if (updateRequired)
			{
				sPList.Update();
			}
			RegisterWelcomePageEventsOnPublishingWeb(PublishingWeb.GetPublishingWeb(currentWeb));
			RegisterCPVEventsOnPagesList(sPList);
			SPContentType contentType = CommonUtilities.GetContentType(currentWeb, ContentTypeId.Page);
			if (newListCreated)
			{
				ProvisioningHelper.ReplaceAllContentTypesOnList(sPList, contentType);
			}
			else
			{
				ProvisioningHelper.AddContentTypeToList(sPList, contentType);
			}
			SPContentType contentType2 = CommonUtilities.GetContentType(currentWeb, ContentTypeId.ArticlePage);
			ProvisioningHelper.AddContentTypeToList(sPList, contentType2);
			SPContentType contentType3 = CommonUtilities.GetContentType(currentWeb, ContentTypeId.WelcomePage);
			ProvisioningHelper.AddContentTypeToList(sPList, contentType3);
			SPContentType contentType4 = CommonUtilities.GetContentType(currentWeb, SPBuiltInContentTypeId.Folder);
			ProvisioningHelper.AddContentTypeToList(sPList, contentType4);
			if (newListCreated || migrationOverride)
			{
				if (enableSchedulingOnPages)
				{
					ScheduledItem.RegisterSchedulingEventOnList(sPList);
				}
				else
				{
					ScheduledItem.UpdateHiddenStateOfDateFields(sPList, hiddenValue: true);
				}
			}
			SPView defaultView = sPList.DefaultView;
			if (defaultView != null)
			{
				SPViewFieldCollection viewFields = defaultView.ViewFields;
				updateRequired = RootProvisioner.SetDefaultPagingLimits(defaultView);
				updateRequired |= ProvisioningHelper.AddFieldToView(sPList, SPBuiltInFieldId.CheckoutUser, viewFields);
				if (enableSchedulingOnPages)
				{
					updateRequired |= ProvisioningHelper.AddFieldToView(sPList, FieldId.StartDate, viewFields);
					updateRequired |= ProvisioningHelper.AddFieldToView(sPList, FieldId.ExpiryDate, viewFields);
				}
				updateRequired |= ProvisioningHelper.AddFieldToView(sPList, FieldId.Contact, viewFields);
				if (updateRequired | ProvisioningHelper.AddFieldToView(sPList, FieldId.PageLayout, viewFields))
				{
					defaultView.Update();
				}
			}
			else
			{
				ULS.SendTraceTag(1681404258u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "No default view - skipped adding fields to pages doclib default view.");
			}
			if (newListCreated || migrationOverride)
			{
				if (enableApprovalWorkflowOnPages)
				{
					ProvisioningHelper.AssociateApprovalWorkflow(currentWeb.Lists, sPList, approvalTaskList, "__PublishingPagesApprovalWorkflowId");
				}
				else
				{
					ProvisioningHelper.DisableApprovalWorkflowOnSubmit(currentWeb, sPList, "__PublishingPagesApprovalWorkflowId");
					ULS.SendTraceTag(926442606u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped associating the approval workflow with list '{0}' because the feature parameters indicated it should not be associated.", text);
				}
			}
			ULS.SendTraceTag(876115041u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "'{0}' document library created.", text);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946235745u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreatePagesDocumentLibrary failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningLibrary", text), ex);
		}
	}

	private void RegisterCPVEventsOnArea()
	{
		ULS.SendTraceTag(879846764u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Begin AreaProvisioner.RegisterCPVEventsOnArea");
		SPEventReceiverDefinitionCollection eventReceivers = currentWeb.EventReceivers;
		Type typeFromHandle = typeof(CPVAreaEventReceiver);
		string fullName = typeFromHandle.FullName;
		string text = typeFromHandle.Assembly.FullName.ToString();
		bool flag = false;
		bool flag2 = false;
		bool flag3 = false;
		foreach (SPEventReceiverDefinition item in eventReceivers)
		{
			if (string.Compare(item.Assembly, text, StringComparison.Ordinal) == 0 && string.Compare(item.Class, fullName, StringComparison.Ordinal) == 0)
			{
				if (item.Type == SPEventReceiverType.WebMoving)
				{
					flag = true;
				}
				else if (item.Type == SPEventReceiverType.WebMoved)
				{
					flag2 = true;
				}
				else if (item.Type == SPEventReceiverType.WebDeleting)
				{
					flag3 = true;
				}
				if (flag && flag2 && flag3)
				{
					break;
				}
			}
		}
		SPEventReceiverDefinition sPEventReceiverDefinition2 = null;
		if (!flag)
		{
			sPEventReceiverDefinition2 = eventReceivers.Add();
			sPEventReceiverDefinition2.Name = "AreaEventReceiver";
			sPEventReceiverDefinition2.SequenceNumber = 1000;
			sPEventReceiverDefinition2.Type = SPEventReceiverType.WebMoving;
			sPEventReceiverDefinition2.Assembly = text;
			sPEventReceiverDefinition2.Class = fullName;
			sPEventReceiverDefinition2.Data = "";
			sPEventReceiverDefinition2.Filter = "";
			sPEventReceiverDefinition2.Update();
			ULS.SendTraceTag(926442607u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RegisterCPVEventsOnArea registered WebMoving handler.");
		}
		if (!flag2)
		{
			sPEventReceiverDefinition2 = eventReceivers.Add();
			sPEventReceiverDefinition2.Name = "AreaEventReceiver";
			sPEventReceiverDefinition2.SequenceNumber = 1000;
			sPEventReceiverDefinition2.Type = SPEventReceiverType.WebMoved;
			sPEventReceiverDefinition2.Assembly = text;
			sPEventReceiverDefinition2.Class = fullName;
			sPEventReceiverDefinition2.Data = "";
			sPEventReceiverDefinition2.Filter = "";
			sPEventReceiverDefinition2.Update();
			ULS.SendTraceTag(926442608u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RegisterCPVEventsOnArea registered WebMoved handler.");
		}
		if (!flag3)
		{
			sPEventReceiverDefinition2 = eventReceivers.Add();
			sPEventReceiverDefinition2.Name = "AreaEventReceiver";
			sPEventReceiverDefinition2.SequenceNumber = 1000;
			sPEventReceiverDefinition2.Type = SPEventReceiverType.WebDeleting;
			sPEventReceiverDefinition2.Assembly = text;
			sPEventReceiverDefinition2.Class = fullName;
			sPEventReceiverDefinition2.Data = "";
			sPEventReceiverDefinition2.Filter = "";
			sPEventReceiverDefinition2.Update();
			ULS.SendTraceTag(926442609u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RegisterCPVEventsOnArea registered WebDeleting handler.");
		}
		ULS.SendTraceTag(879846765u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "End AreaProvisioner.RegisterCPVEventsOnArea");
	}

	private static void RegisterCPVEventsOnPagesList(SPList pagesList)
	{
		ULS.SendTraceTag(879846766u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Begin AreaProvisioner.RegisterCPVEventsOnPagesList");
		SPEventReceiverDefinitionCollection eventReceivers = pagesList.EventReceivers;
		Type typeFromHandle = typeof(PagesListCPVEventReceiver);
		string fullName = typeFromHandle.FullName;
		string text = typeFromHandle.Assembly.FullName.ToString();
		bool flag = false;
		bool flag2 = false;
		bool flag3 = false;
		bool flag4 = false;
		bool flag5 = false;
		foreach (SPEventReceiverDefinition item in eventReceivers)
		{
			if (string.Compare(item.Assembly, text, StringComparison.Ordinal) == 0 && string.Compare(item.Class, fullName, StringComparison.Ordinal) == 0)
			{
				if (item.Type == SPEventReceiverType.ItemUpdated)
				{
					flag = true;
				}
				else if (item.Type == SPEventReceiverType.ItemCheckedIn)
				{
					flag2 = true;
				}
				else if (item.Type == SPEventReceiverType.ItemAdded)
				{
					flag3 = true;
				}
				else if (item.Type == SPEventReceiverType.ItemDeleting)
				{
					flag4 = true;
				}
				else if (item.Type == SPEventReceiverType.ItemDeleted)
				{
					flag5 = true;
				}
				if (flag && flag2 && flag3 && flag5)
				{
					break;
				}
			}
		}
		SPEventReceiverDefinition sPEventReceiverDefinition2 = null;
		if (!flag)
		{
			sPEventReceiverDefinition2 = eventReceivers.Add();
			sPEventReceiverDefinition2.Name = "PagesListEventReceiverName";
			sPEventReceiverDefinition2.SequenceNumber = 1002;
			sPEventReceiverDefinition2.Type = SPEventReceiverType.ItemUpdated;
			sPEventReceiverDefinition2.Assembly = text;
			sPEventReceiverDefinition2.Class = fullName;
			sPEventReceiverDefinition2.Data = "";
			sPEventReceiverDefinition2.Filter = "";
			sPEventReceiverDefinition2.Update();
			ULS.SendTraceTag(926442610u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RegisterCPVEventsOnPagesList registered ItemUpdated handler.");
		}
		if (!flag2)
		{
			sPEventReceiverDefinition2 = eventReceivers.Add();
			sPEventReceiverDefinition2.Name = "PagesListEventReceiverName";
			sPEventReceiverDefinition2.SequenceNumber = 1003;
			sPEventReceiverDefinition2.Type = SPEventReceiverType.ItemCheckedIn;
			sPEventReceiverDefinition2.Assembly = text;
			sPEventReceiverDefinition2.Class = fullName;
			sPEventReceiverDefinition2.Data = "";
			sPEventReceiverDefinition2.Filter = "";
			sPEventReceiverDefinition2.Update();
			ULS.SendTraceTag(926442611u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RegisterCPVEventsOnPagesList registered ItemCheckedIn handler.");
		}
		if (!flag3)
		{
			sPEventReceiverDefinition2 = eventReceivers.Add();
			sPEventReceiverDefinition2.Name = "PagesListEventReceiverName";
			sPEventReceiverDefinition2.SequenceNumber = 1004;
			sPEventReceiverDefinition2.Type = SPEventReceiverType.ItemAdded;
			sPEventReceiverDefinition2.Assembly = text;
			sPEventReceiverDefinition2.Class = fullName;
			sPEventReceiverDefinition2.Data = "";
			sPEventReceiverDefinition2.Filter = "";
			sPEventReceiverDefinition2.Update();
			ULS.SendTraceTag(926442612u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RegisterCPVEventsOnPagesList registered ItemAdded handler.");
		}
		if (!flag4)
		{
			sPEventReceiverDefinition2 = eventReceivers.Add();
			sPEventReceiverDefinition2.Name = "PagesListEventReceiverName";
			sPEventReceiverDefinition2.SequenceNumber = 1005;
			sPEventReceiverDefinition2.Type = SPEventReceiverType.ItemDeleting;
			sPEventReceiverDefinition2.Assembly = text;
			sPEventReceiverDefinition2.Class = fullName;
			sPEventReceiverDefinition2.Data = "";
			sPEventReceiverDefinition2.Filter = "";
			sPEventReceiverDefinition2.Update();
			ULS.SendTraceTag(946759782u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RegisterCPVEventsOnPagesList registered ItemDeleting handler.");
		}
		if (!flag5)
		{
			sPEventReceiverDefinition2 = eventReceivers.Add();
			sPEventReceiverDefinition2.Name = "PagesListEventReceiverName";
			sPEventReceiverDefinition2.SequenceNumber = 1006;
			sPEventReceiverDefinition2.Type = SPEventReceiverType.ItemDeleted;
			sPEventReceiverDefinition2.Assembly = text;
			sPEventReceiverDefinition2.Class = fullName;
			sPEventReceiverDefinition2.Data = "";
			sPEventReceiverDefinition2.Filter = "";
			sPEventReceiverDefinition2.Update();
			ULS.SendTraceTag(926442613u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RegisterCPVEventsOnPagesList registered ItemDeleted handler.");
		}
		ULS.SendTraceTag(879846767u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "End AreaProvisioner.RegisterCPVEventsOnPagesList");
	}

	private void CreateImagesLibrary(SPList approvalTaskList)
	{
		string text = Resources.GetString(ResourceFileType.Templates, "ListNameImages");
		try
		{
			SPListCollection lists = currentWeb.Lists;
			bool newListCreated = false;
			Guid[] previousVersionFeatureIds = new Guid[1] { WssFeatureIds.DocumentLibrary };
			SPList list = ProvisioningHelper.AddList(lists, "PublishingImages", "$Resources:cmscore,ListNameImages;", "$Resources:cmscore,ListDescriptionImages;", FeatureIds.AssetLibrary, previousVersionFeatureIds, PublishingTemplateType.AssetLibraryTemplateType, out newListCreated);
			imagesListId = list.ID;
			bool updateRequired = false;
			if (!list.EnableFolderCreation)
			{
				list.EnableFolderCreation = true;
				updateRequired = true;
			}
			if (list.AllowDeletion)
			{
				list.AllowDeletion = false;
				updateRequired = true;
			}
			if (newListCreated)
			{
				ProvisioningHelper.SetVersioningOnList(list, versioningOnImages, ref updateRequired);
				if (enableModerationOnImages != list.EnableModeration)
				{
					list.EnableModeration = enableModerationOnImages;
					updateRequired = true;
				}
				if (list.ForceCheckout != requireCheckoutOnImages)
				{
					list.ForceCheckout = requireCheckoutOnImages;
					updateRequired = true;
				}
				if (SPUtility.ContextCompatibilityLevel >= 15)
				{
					ProvisioningHelper.SetListAsSiteAssetsLibrary(list, ref updateRequired);
				}
			}
			if (updateRequired)
			{
				list.Update();
			}
			ProvisioningHelper.AddSchedulingFieldsToAssetLibrary(ref list, rootWeb);
			if (newListCreated)
			{
				if (enableSchedulingOnImages)
				{
					ScheduledItem.RegisterSchedulingEventOnList(list);
				}
				else
				{
					ScheduledItem.UpdateHiddenStateOfDateFields(list, hiddenValue: true);
				}
			}
			bool flag = false;
			SPView defaultView = list.DefaultView;
			if (defaultView != null)
			{
				SPViewFieldCollection viewFields = defaultView.ViewFields;
				flag = RootProvisioner.SetDefaultPagingLimits(defaultView);
				flag |= ProvisioningHelper.AddFieldToView(list, SPBuiltInFieldId.CheckoutUser, viewFields);
				flag |= ProvisioningHelper.AddFieldToView(list, SPBuiltInFieldId.ThumbnailOnForm, viewFields);
				flag |= ProvisioningHelper.AddFieldToView(list, SPBuiltInFieldId.ImageWidth, viewFields);
				flag |= ProvisioningHelper.AddFieldToView(list, SPBuiltInFieldId.ImageHeight, viewFields);
				flag |= ProvisioningHelper.RemoveFieldOnView(list, SPBuiltInFieldId.ImageSize, viewFields);
				if (enableSchedulingOnImages)
				{
					flag |= ProvisioningHelper.AddFieldToView(list, FieldId.StartDate, viewFields);
					flag |= ProvisioningHelper.AddFieldToView(list, FieldId.ExpiryDate, viewFields);
				}
				if (flag)
				{
					defaultView.Update();
				}
			}
			else
			{
				ULS.SendTraceTag(1681404259u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "No default view - skipped adding fields to images doclib default view.");
			}
			if (newListCreated)
			{
				if (enableApprovalWorkflowOnImages)
				{
					ProvisioningHelper.AssociateApprovalWorkflow(currentWeb.Lists, list, approvalTaskList, "__PublishingImagesApprovalWorkflowId");
				}
				else
				{
					ProvisioningHelper.DisableApprovalWorkflowOnSubmit(currentWeb, list, "__PublishingImagesApprovalWorkflowId");
					ULS.SendTraceTag(947288182u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped associating the approval workflow with list '{0}' because the feature parameters indicated it should not be associated.", text);
				}
			}
			if (SPUtility.ContextCompatibilityLevel >= 15)
			{
				ProvisioningHelper.MarkPublishingFieldsExplicitInAssetLibraryDefaultView(list);
			}
			ULS.SendTraceTag(876115043u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "'{0}' document library created.", text);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946235746u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateImagesLibrary failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningLibrary", text), ex);
		}
	}

	private void CreateDocumentsDocumentLibrary(SPList approvalTaskList)
	{
		string text = Resources.GetString(ResourceFileType.Templates, "ListNameDocuments");
		try
		{
			SPListCollection lists = currentWeb.Lists;
			bool newListCreated = false;
			bool updateRequired = false;
			SPList sPList = ProvisioningHelper.AddList(lists, "Documents", "$Resources:cmscore,ListNameDocuments;", "$Resources:cmscore,ListDescriptionDocuments;", WssFeatureIds.DocumentLibrary, null, SPListTemplateType.DocumentLibrary, out newListCreated);
			documentsListId = sPList.ID;
			sPList.EnableFolderCreation = true;
			sPList.AllowDeletion = false;
			if (newListCreated || migrationOverride)
			{
				ProvisioningHelper.SetVersioningOnList(sPList, versioningOnDocuments, ref updateRequired);
				if (sPList.EnableModeration != enableModerationOnDocuments)
				{
					sPList.EnableModeration = enableModerationOnDocuments;
					updateRequired = true;
				}
				if (sPList.ForceCheckout != requireCheckoutOnDocuments)
				{
					sPList.ForceCheckout = requireCheckoutOnDocuments;
					updateRequired = true;
				}
			}
			if (!sPList.EnableFolderCreation)
			{
				sPList.EnableFolderCreation = true;
				updateRequired = true;
			}
			if (sPList.AllowDeletion)
			{
				sPList.AllowDeletion = false;
				updateRequired = true;
			}
			if (updateRequired)
			{
				sPList.Update();
			}
			ProvisioningHelper.AddSchedulingFieldsToDocLib(sPList, rootWeb);
			if (newListCreated || migrationOverride)
			{
				if (enableSchedulingOnDocuments)
				{
					ScheduledItem.RegisterSchedulingEventOnList(sPList);
				}
				else
				{
					ScheduledItem.UpdateHiddenStateOfDateFields(sPList, hiddenValue: true);
				}
			}
			SPView defaultView = sPList.DefaultView;
			if (defaultView != null)
			{
				SPViewFieldCollection viewFields = defaultView.ViewFields;
				updateRequired = RootProvisioner.SetDefaultPagingLimits(defaultView);
				updateRequired |= ProvisioningHelper.AddFieldToView(sPList, SPBuiltInFieldId.CheckoutUser, viewFields);
				if (enableSchedulingOnDocuments)
				{
					updateRequired |= ProvisioningHelper.AddFieldToView(sPList, FieldId.StartDate, viewFields);
					updateRequired |= ProvisioningHelper.AddFieldToView(sPList, FieldId.ExpiryDate, viewFields);
				}
				if (updateRequired)
				{
					defaultView.Update();
				}
			}
			else
			{
				ULS.SendTraceTag(1681404260u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "No default view - skipped adding fields to documents doclib default view.");
			}
			documentsListId = sPList.ID;
			if (newListCreated || migrationOverride)
			{
				if (enableApprovalWorkflowOnDocuments)
				{
					ProvisioningHelper.AssociateApprovalWorkflow(currentWeb.Lists, sPList, approvalTaskList, "__PublishingDocumentsApprovalWorkflowId");
				}
				else
				{
					ProvisioningHelper.DisableApprovalWorkflowOnSubmit(currentWeb, sPList, "__PublishingDocumentsApprovalWorkflowId");
					ULS.SendTraceTag(947288183u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped associating the approval workflow with list '{0}' because the feature parameters indicated it should not be associated.", text);
				}
			}
			ULS.SendTraceTag(876115044u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "'{0}' document library created.", text);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946235747u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateDocumentsDocumentLibrary failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningLibrary", text), ex);
		}
	}

	private static void RegisterWelcomePageEventsOnPublishingWeb(PublishingWeb area)
	{
		ULS.SendTraceTag(913275505u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Start AreaProvisioner.RegisterWelcomePageEventsOnPublishingWeb()");
		Type typeFromHandle = typeof(PublishingWebEventReceiver);
		string text = typeFromHandle.Assembly.FullName.ToString();
		string fullName = typeFromHandle.FullName;
		SPEventReceiverType sPEventReceiverType = SPEventReceiverType.ItemDeleting;
		SPEventReceiverType sPEventReceiverType2 = SPEventReceiverType.ItemFileMoving;
		SPEventReceiverDefinitionCollection eventReceivers = area.Web.EventReceivers;
		bool flag = false;
		bool flag2 = false;
		foreach (SPEventReceiverDefinition item in eventReceivers)
		{
			if (string.Compare(item.Assembly, text, StringComparison.Ordinal) == 0 && string.Compare(item.Class, fullName, StringComparison.Ordinal) == 0)
			{
				if (item.Type == sPEventReceiverType)
				{
					flag = true;
				}
				else if (item.Type == sPEventReceiverType2)
				{
					flag2 = true;
				}
				if (flag && flag2)
				{
					break;
				}
			}
		}
		if (!flag)
		{
			SPEventReceiverDefinition sPEventReceiverDefinition2 = eventReceivers.Add();
			sPEventReceiverDefinition2.Name = "Item Deleting Event Handler Preventing Welcome Page Delete";
			sPEventReceiverDefinition2.Type = sPEventReceiverType;
			sPEventReceiverDefinition2.Assembly = text;
			sPEventReceiverDefinition2.Class = fullName;
			sPEventReceiverDefinition2.Update();
			ULS.SendTraceTag(913275506u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RegisterWelcomePageEventsOnPublishingWeb registered ItemDeleting handler.");
		}
		if (!flag2)
		{
			SPEventReceiverDefinition sPEventReceiverDefinition3 = eventReceivers.Add();
			sPEventReceiverDefinition3.Name = "File Moving Event Handler For Handling Rename of Welcome Page";
			sPEventReceiverDefinition3.Type = sPEventReceiverType2;
			sPEventReceiverDefinition3.Assembly = text;
			sPEventReceiverDefinition3.Class = fullName;
			sPEventReceiverDefinition3.Update();
			ULS.SendTraceTag(913275507u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RegisterWelcomePageEventsOnPublishingWeb registered ItemFileMoving handler.");
		}
		ULS.SendTraceTag(913275508u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "End AreaProvisioner.RegisterWelcomePageEventsOnPublishingWeb()");
	}

	private static void EnsureThemedStylesForNewAreaLanguages(PublishingWeb area)
	{
		SPWeb web = area.Web;
		ULS.SendTraceTag(2110147u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "area.EnsureThemedStylesForNewAreaLanguages() starts");
		HashSet<int> hashSet = new HashSet<int>(web.SupportedUICultures.Select((CultureInfo culture) => culture.LCID));
		if (hashSet.Count > 0 && !SPTheme.EnsureThemedStylesForLocales(web, hashSet))
		{
			ULS.SendTraceTag(2110148u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Did not generate themed stylesheets for additional languages on new area. This could be because all required languages were already available, or because an error was encountered. See earlier in the log for more details.");
		}
		ULS.SendTraceTag(2110149u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "area.EnsureThemedStylesForNewAreaLanguages() ends");
	}
}
