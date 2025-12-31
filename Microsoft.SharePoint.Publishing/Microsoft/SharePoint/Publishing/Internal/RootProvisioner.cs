using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Principal;
using System.Web;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.FieldTypes;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal;

internal sealed class RootProvisioner
{
	[Flags]
	private enum RolePermissions : ulong
	{
		None = 0uL,
		Approver = 0x1B03C4313FFuL,
		HierarchyManager = 0x400001F07EE71BEFuL,
		Viewer = 0x30021uL
	}

	internal const string JobIdFieldDisplayName = "JobId";

	internal const string ItemUrlFieldDisplayName = "ItemUrl";

	internal const string ItemTypeFieldDisplayName = "ItemType";

	internal const string LROUserNameFieldDisplayName = "User Name";

	internal const string LROStatusFieldDisplayName = "Status";

	internal const string LROWaitMessageFieldDisplayName = "Wait Message";

	internal const string LROStatusDescriptionFieldDisplayName = "Status Description";

	internal const string LRONavigateWhenDoneUrlFieldDisplayName = "Url to Navigate To";

	internal const string LROGearsImageUrlFieldDisplayName = "Gears Image";

	internal const string LRORetryNavigateUrlFieldDisplayName = "Url to Retry";

	internal const string LROTotalOperationsToBePerformedFieldDisplayName = "Total number of Operations";

	internal const string LROOperationsPerformedFieldDisplayName = "Operations Performed";

	internal const string LROTimeStartedFieldDisplayName = "Time Started";

	internal const string LROTimeLastUpdatedFieldDisplayName = "Time Last Updated";

	internal const string LROErrorsEncounteredDisplayName = "Errors Encountered";

	internal const string LROSuccessesEncounteredDisplayName = "Sucesses Encountered";

	internal const string LROUserRequestedCancel = "User Requested Cancel";

	internal const string LROUserCanCancel = "User Can Cancel";

	internal const string LRORedirectWhenFinished = "Redirect When Finished";

	internal const string LRORetryInformation = "Retry Information";

	internal const string LROPreviousJobId = "Previous JobId";

	internal const string LROOriginalJobId = "Original JobId";

	internal const string LROJobType = "Type Of Job";

	internal const string LROJobTypeInternalName = "Type_x0020_Of_x0020_Job";

	internal const string RelationshipListGroupIDFieldDisplayName = "GroupID";

	internal const string RelationshipListObjectUrlFieldDisplayName = "ObjectID";

	internal const string RelationshipListParentUrlFieldDisplayName = "ParentAreaID";

	internal const string RelationshipListDeletedFieldDisplayName = "Deleted";

	internal const string RelationshipListGroupGuidFieldDisplayName = "GroupGuid";

	internal const string RelationshipListLastPropagatedSourcePageVersionFieldDisplayName = "LastPropagatedSourcePageVersion";

	internal const string RelationshipListEntryTypeFieldDisplayName = "EntryType";

	internal const string RelationshipListEntryStatusDisplayName = "Status";

	internal const string RelationshipListEntryLabelIdDisplayName = "Label";

	internal const string NotificationListUrlFieldDisplayName = "PageURL";

	internal const string NotificationListDeliveryDateFieldDisplayName = "DeliveryDate";

	internal const string VariationLabelLabelFieldInternalName = "Title";

	internal const string VariationLabelLabelFieldDisplayName = "Label";

	internal const string VariationLabelFlagControlDisplayNameFieldDisplayName = "Flag Control Display Name";

	internal const string VariationLabelLanguageFieldDisplayName = "Language";

	internal const string VariationLabelLocaleFieldDisplayName = "Locale";

	internal const string VariationLabelIsSourceFieldDisplayName = "Is Source";

	internal const string VariationLabelIsSourceFieldInternalName = "Is_x0020_Source";

	internal const string VariationLabelDescriptionFieldDisplayName = "Description";

	internal const string VariationLabelHierarchyCreationModeFieldDisplayName = "Hierarchy Creation Mode";

	internal const string VariationLabelHierarchyCreationModePublishingSitesAndAllPages = "Publishing Sites and All Pages";

	internal const string VariationLabelHierarchyCreationModeRootSitesOnly = "Root Sites Only";

	internal const string VariationLabelHierarchyCreationModePublishingSitesOnly = "Publishing Sites Only";

	internal const string VariationLabelHierarchyIsCreatedFieldDisplayName = "Hierarchy Is Created";

	internal const string VariationLabelTopWebUrlFieldDisplayName = "Top Web URL";

	internal const string VariationLabelNotificationModeDisplayName = "NotificationMode";

	internal const string VariationRootPageLayoutName = "VariationRootPageLayout.aspx";

	internal const string VariationRootPageName = "VariationRoot.aspx";

	internal const string LROStatusListName = "Long Running Operation Status";

	internal const string ReusableTextTypeFieldInternalName = "ContentCategory";

	internal const string ReusableTextAutomaticUpdateFieldInternalName = "AutomaticUpdate";

	internal const string ReusableShowInRibbonFieldInternalName = "ShowInRibbon";

	internal const string ReusableTextFieldInternalName = "ReusableText";

	internal const string ReusableHtmlFieldInternalName = "ReusableHtml";

	internal const string ReportsListBaseTypeFieldId = "{33254558-5F60-43a1-8C30-F02BEE20D03A}";

	internal const string ReportsListQueryXmlFieldId = "{0500C41A-0F80-4b01-9892-7C085EB461AB}";

	internal const string ReportsListTitleIdFieldId = "{8C4CFE39-587C-45b0-9754-71810A01C5E2}";

	internal const string ReportsListDescIdFieldId = "{9A0A9832-8BF1-4de4-A809-C97BD256FBE7}";

	internal const uint ViewRowLimit = 30u;

	private SPWeb rootWeb;

	private bool allowRss = true;

	private ProvisioningHelper.VersioningSettings versioningOnDocuments;

	private ProvisioningHelper.VersioningSettings versioningOnImages;

	private ProvisioningHelper.VersioningSettings versioningOnReusableContent;

	private bool enableModerationOnDocuments = true;

	private bool enableModerationOnImages = true;

	private bool enableModerationOnReusableContent = true;

	private bool enableApprovalWorkflowOnDocuments;

	private bool enableApprovalWorkflowOnImages;

	private bool requireCheckoutOnDocuments = true;

	private bool requireCheckoutOnImages = true;

	private bool enableSchedulingOnDocuments;

	private bool enableSchedulingOnImages;

	private bool initialAllowAutoIndexing;

	private PublishingSite pubSite;

	private PageLayoutCollection pageLayoutCollection;

	internal static string ReusableTextListName => Resources.GetString(ResourceFileType.Templates, "ReusableTextListName");

	internal static string ReusableTextListUrlName => "ReusableContent";

	internal static string ReusableTextContentPreviewViewName => ProvisioningHelper.GetReusableListViewName("ReusableTextContentPreviewViewName");

	internal static string ReusableTextAutomaticUpdateEnabledViewName => ProvisioningHelper.GetReusableListViewName("ReusableTextAutomaticUpdateEnabledViewName");

	internal static string ReusableTextAutomaticUpdateDisabledViewName => ProvisioningHelper.GetReusableListViewName("ReusableTextAutomaticUpdateDisabledViewName");

	internal static string VariationLabelsListName => Resources.GetString(ResourceFileType.Templates, "VariationLabelsListName", useUICulture: false);

	internal static string VariationLabelsListDescription => Resources.GetString(ResourceFileType.Templates, "VariationLabelsListDescription");

	internal static string RelationshipsListName => Resources.GetString(ResourceFileType.Templates, "RelationshipsListName", useUICulture: false);

	internal static string RelationshipsListDescription => Resources.GetString(ResourceFileType.Templates, "RelationshipsListDescription");

	internal static string ReportsListName => Resources.GetString(ResourceFileType.Templates, "SmtReportsListName");

	internal static string ReportsListDescription => Resources.GetString(ResourceFileType.Templates, "SmtReportsListDescription");

	internal static string ReportsListQueryDisplayName => Resources.GetString(ResourceFileType.Templates, "SmtReportTitle");

	internal static string ReportsListQueryXml => Resources.GetString(ResourceFileType.Templates, "SmtCamlQuery");

	internal static string ReportsListBaseTypeXml => Resources.GetString(ResourceFileType.Templates, "SmtListType");

	internal static string ReportsListQueryDescription => Resources.GetString(ResourceFileType.Templates, "SmtReportsListDescriptionFieldName");

	internal static string PublishedLinksListName => Resources.GetString(ResourceFileType.Templates, "PublishedLinksListName");

	internal static string PublishedLinksListUrlName => "PublishedLinks";

	internal static Guid ReportsListBaseTypeXmlInternalName => new Guid("{33254558-5F60-43a1-8C30-F02BEE20D03A}");

	internal static Guid ReportsListQueryXmlInternalName => new Guid("{0500C41A-0F80-4b01-9892-7C085EB461AB}");

	internal static Guid ReportsListTitleIdInternalName => new Guid("{8C4CFE39-587C-45b0-9754-71810A01C5E2}");

	internal static Guid ReportsListDescIdInternalName => new Guid("{9A0A9832-8BF1-4de4-A809-C97BD256FBE7}");

	private PageLayoutCollection PageLayoutCollection => pageLayoutCollection;

	internal static bool SetDefaultPagingLimits(SPView view)
	{
		if (view != null)
		{
			bool result = !view.Paged || view.RowLimit != 30;
			view.RowLimit = 30u;
			view.Paged = true;
			return result;
		}
		return false;
	}

	internal RootProvisioner(SPSite site, bool allowRss, ProvisioningHelper.VersioningSettings versioningOnDocuments, ProvisioningHelper.VersioningSettings versioningOnImages, ProvisioningHelper.VersioningSettings versioningOnReusableContent, bool enableModerationOnDocuments, bool enableModerationOnImages, bool enableModerationOnReusableContent, bool enableApprovalWorkflowOnDocuments, bool enableApprovalWorkflowOnImages, bool requireCheckoutOnDocuments, bool requireCheckoutOnImages, bool enableSchedulingOnDocuments, bool enableSchedulingOnImages, bool initialAllowAutoIndexing)
	{
		pubSite = new PublishingSite(site);
		rootWeb = site.RootWeb;
		this.allowRss = allowRss;
		this.versioningOnDocuments = versioningOnDocuments;
		this.versioningOnImages = versioningOnImages;
		this.versioningOnReusableContent = versioningOnReusableContent;
		this.enableModerationOnDocuments = enableModerationOnDocuments;
		this.enableModerationOnImages = enableModerationOnImages;
		this.enableModerationOnReusableContent = enableModerationOnReusableContent;
		this.requireCheckoutOnDocuments = requireCheckoutOnDocuments;
		this.requireCheckoutOnImages = requireCheckoutOnImages;
		this.enableSchedulingOnDocuments = enableSchedulingOnDocuments;
		this.enableSchedulingOnImages = enableSchedulingOnImages;
		this.initialAllowAutoIndexing = initialAllowAutoIndexing;
		if (enableApprovalWorkflowOnDocuments || enableApprovalWorkflowOnImages)
		{
			ULS.SendTraceTag(947156336u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "ApprovalWorkflowCheck: PublishingResources feature is being activated on site {0} with enableApprovalWorkflowOnDocuments == {1} and enableApprovalWorkflowOnImages == {2}.  Checking to see if the required WSS features are activated.", site.Url, enableApprovalWorkflowOnDocuments.ToString(), enableApprovalWorkflowOnImages.ToString());
			if (!ProvisioningHelper.IsWorkflowActive(site))
			{
				ULS.SendTraceTag(947156337u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "ApprovalWorkflowCheck: PublishingResources feature is being activated on site {0} with enableApprovalWorkflowOnDocuments == {1} and enableApprovalWorkflowOnImages == {2}.  But the Workflow features are not active. Disabling approval workflow(s).", site.Url, enableApprovalWorkflowOnDocuments.ToString(), enableApprovalWorkflowOnImages.ToString());
			}
			else
			{
				ULS.SendTraceTag(947156338u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "ApprovalWorkflowCheck: PublishingResources feature is being activated on site {0} with enableApprovalWorkflowOnDocuments == {1} and enableApprovalWorkflowOnImages == {2}.  All the Workflow features are active. Enabling approval workflow(s).", site.Url, enableApprovalWorkflowOnDocuments.ToString(), enableApprovalWorkflowOnImages.ToString());
				this.enableApprovalWorkflowOnDocuments = enableApprovalWorkflowOnDocuments;
				this.enableApprovalWorkflowOnImages = enableApprovalWorkflowOnImages;
			}
		}
	}

	internal void Provision()
	{
		ULS.SendTraceTag(947156339u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RootProvisioner.Provision() called with with allowRss = '{0}', versioningOnDocuments = {1}, versioningOnImages = {2}, versioningOnReusableContent = {3}, enableModerationOnDocuments = {4}, enableModerationOnImages = {5}, enableModerationOnReusableContent = {6}, enableApprovalWorkflowOnDocuments = {7}, enableApprovalWorkflowOnImages = {8}, requireCheckoutOnDocuments = {9}, requireCheckoutOnImages = {10}, enableSchedulingOnDocuments = {11}, enableSchedulingOnImages = {12}.", allowRss.ToString(), versioningOnDocuments.ToString(), versioningOnImages.ToString(), versioningOnReusableContent.ToString(), enableModerationOnDocuments.ToString(), enableModerationOnImages.ToString(), enableModerationOnReusableContent.ToString(), enableApprovalWorkflowOnDocuments.ToString(), enableApprovalWorkflowOnImages.ToString(), requireCheckoutOnDocuments.ToString(), requireCheckoutOnImages.ToString(), enableSchedulingOnDocuments.ToString(), enableSchedulingOnImages.ToString());
		CmsSecurityUtilities.RunWithAllowUnsafeUpdates(rootWeb, delegate
		{
			SPList sPList = CreateCacheProfilesList();
			ConfigureMasterPageGallery(sPList);
			SPList styleLibrary = ProvisioningHelper.CreateStyleDocumentLibrary(rootWeb.Lists, createStyleSheetFolder: true);
			SPList quickDeployItemsLists = CreateQuickDeployItemsList();
			SPList approvalTaskList = ProvisioningHelper.CreateApprovalTaskList(rootWeb.Lists);
			CreateDocumentsDocumentLibrary(approvalTaskList);
			SPList imagesLibrary = CreateImagesDocumentLibrary(approvalTaskList);
			SPList publishedLinksList = CreatePublishedLinksList();
			SPList lroList = CreateLROList();
			CreateNotificationList();
			CreateReportsList();
			SPList variationRelationshipList = CreateRelationshipList();
			SPList variationLabelsList = CreateVariationLabelsList();
			CreateReusableTextList();
			CreateConsoleXmlFiles();
			AddSecuritySettings(rootWeb, styleLibraryOnly: false, styleLibrary, quickDeployItemsLists, sPList, lroList, variationRelationshipList, variationLabelsList, publishedLinksList, imagesLibrary);
			ProvisioningHelper.AddOrUpdateWebProperty(rootWeb.Url, rootWeb.AllProperties, "__CacheProfileListId", sPList.ID);
			rootWeb.AllowAutomaticASPXPageIndexing = initialAllowAutoIndexing;
			ProvisioningHelper.DisableSaveSiteAsTemplateOnWeb(rootWeb);
			rootWeb.Update();
			if (pubSite.Site.WebApplication.AllowDesigner)
			{
				pubSite.Site.AllowDesigner = true;
			}
			if (pubSite.Site.WebApplication.AllowMasterPageEditing)
			{
				pubSite.Site.AllowMasterPageEditing = true;
			}
			if (pubSite.Site.WebApplication.AllowRevertFromTemplate)
			{
				pubSite.Site.AllowRevertFromTemplate = true;
			}
			if (pubSite.Site.WebApplication.ShowURLStructure)
			{
				pubSite.Site.ShowURLStructure = true;
			}
		});
		pubSite.Site.SyndicationEnabled = allowRss;
		ULS.SendTraceTag(909259893u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root web updated.");
	}

	internal void Unprovision()
	{
		if (!ProvisioningHelper.DeleteDocLibIfEmpty(rootWeb, "SiteCollectionDocuments"))
		{
			ProvisioningHelper.DisableApprovalWorkflowOnSubmit(rootWeb, "SiteCollectionDocuments", "__PublishingSiteDocumentsApprovalWorkflowId");
		}
		if (!ProvisioningHelper.DeleteDocLibIfEmpty(rootWeb, "SiteCollectionImages"))
		{
			ProvisioningHelper.DisableApprovalWorkflowOnSubmit(rootWeb, "SiteCollectionImages", "__PublishingSiteImagesApprovalWorkflowId");
		}
		ProvisioningHelper.DeleteDocLibIfEmpty(rootWeb, "Style Library");
		ProvisioningHelper.DeleteListIfEmpty(rootWeb, "Quick Deploy Items");
		ProvisioningHelper.DeleteListIfEmpty(rootWeb, "Cache Profiles");
		ProvisioningHelper.DeleteListIfEmpty(rootWeb, "Notification Pages");
		ProvisioningHelper.DeleteListIfEmpty(rootWeb, "Reports List");
		ProvisioningHelper.DeleteListIfEmpty(rootWeb, "Relationships List");
		ProvisioningHelper.DeleteListIfEmpty(rootWeb, "Variation Labels");
		ProvisioningHelper.DeleteListIfEmpty(rootWeb, ReusableTextListUrlName);
		RemovePublishingSiteProperties();
		UnconfigureMasterPageGallery();
	}

	internal void RemovePublishingSiteProperties()
	{
		ProvisioningHelper.RemoveWebProperty(rootWeb.Url, rootWeb.AllProperties, "__CacheProfileListId");
		ProvisioningHelper.RemoveWebProperty(rootWeb.Url, rootWeb.AllProperties, "__SiteColDocumentsListId");
		ProvisioningHelper.RemoveWebProperty(rootWeb.Url, rootWeb.AllProperties, "__SiteColImagesListId");
		ProvisioningHelper.RemoveWebProperty(rootWeb.Url, rootWeb.AllProperties, "__PublishingSiteDocumentsApprovalWorkflowId");
		ProvisioningHelper.RemoveWebProperty(rootWeb.Url, rootWeb.AllProperties, "__PublishingSiteImagesApprovalWorkflowId");
	}

	internal static void AddSecuritySettings(SPWeb rootWeb, bool styleLibraryOnly, SPList styleLibrary, SPList quickDeployItemsLists, SPList cacheProfileList, SPList lroList, SPList variationRelationshipList, SPList variationLabelsList, SPList publishedLinksList, SPList imagesLibrary)
	{
		CommonUtilities.ConfirmNotNull(rootWeb, "rootWeb");
		CommonUtilities.ConfirmNotNull(styleLibrary, "styleLibrary");
		if (!styleLibraryOnly)
		{
			CommonUtilities.ConfirmNotNull(quickDeployItemsLists, "quickDeployItemsLists");
			CommonUtilities.ConfirmNotNull(cacheProfileList, "cacheProfileList");
			CommonUtilities.ConfirmNotNull(lroList, "lroList");
			CommonUtilities.ConfirmNotNull(variationRelationshipList, "variationRelationshipList");
			CommonUtilities.ConfirmNotNull(variationLabelsList, "variationLabelsList");
			CommonUtilities.ConfirmNotNull(publishedLinksList, "publishedLinksList");
			CommonUtilities.ConfirmNotNull(imagesLibrary, "imagesLibrary");
		}
		SPGroup sPGroup = null;
		SPGroup sPGroup2 = null;
		SPGroup sPGroup3 = null;
		SPGroup sPGroup4 = null;
		SPGroup sPGroup5 = null;
		SPGroup sPGroup6 = null;
		if (!rootWeb.Provisioned)
		{
			ULS.SendTraceTag(959590522u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Creating the default SharePoint Site security groups.");
			SPUser owner = rootWeb.Site.Owner;
			SPUser secondaryContact = rootWeb.Site.SecondaryContact;
			string userLogin = null;
			if (owner != null && !owner.IsDomainGroup)
			{
				userLogin = owner.LoginName;
			}
			string userLogin2 = null;
			if (secondaryContact != null && !secondaryContact.IsDomainGroup)
			{
				userLogin2 = secondaryContact.LoginName;
			}
			rootWeb.CreateDefaultAssociatedGroups(userLogin, userLogin2, rootWeb.Title);
			ULS.SendTraceTag(959590753u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created the default SharePoint Site security groups.");
		}
		try
		{
			ULS.SendTraceTag(896492647u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Creating security groups.");
			SPGroupCollection siteGroups = rootWeb.SiteGroups;
			SPUser currentUser = rootWeb.CurrentUser;
			bool addOwnerToGroup = true;
			if (rootWeb.Site.SystemAccount.ID == currentUser.ID)
			{
				addOwnerToGroup = false;
			}
			sPGroup = ProvisioningHelper.AddSecurityGroup(siteGroups, Resources.GetString("GroupNameRootWebMpg"), Resources.GetString("GroupDescriptionRootWebMpg15"), currentUser, addOwnerToGroup);
			sPGroup2 = ProvisioningHelper.AddSecurityGroup(siteGroups, Resources.GetString("GroupNameDesigners"), Resources.GetString("GroupDescriptionDesigners"), currentUser, addOwnerToGroup);
			sPGroup3 = ProvisioningHelper.AddSecurityGroup(siteGroups, Resources.GetString("GroupNameHierarchyManagers"), Resources.GetString("GroupDescriptionHierarchyManagers"), currentUser, addOwnerToGroup);
			sPGroup4 = ProvisioningHelper.AddSecurityGroup(siteGroups, Resources.GetString("GroupNameApprovers"), Resources.GetString("GroupDescriptionApprovers"), currentUser, addOwnerToGroup);
			sPGroup5 = ProvisioningHelper.AddSecurityGroup(siteGroups, Resources.GetString("GroupNameViewers"), Resources.GetString("GroupDescriptionViewers"), currentUser, addOwnerToGroup);
			sPGroup6 = ProvisioningHelper.AddSecurityGroup(siteGroups, Resources.GetString("GroupNameQuickDeployUsers"), Resources.GetString("GroupDescriptionQuickDeployUsers"), currentUser, addOwnerToGroup);
			ULS.SendTraceTag(876115313u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created security groups.");
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946235770u, ULSCat.msoulscat_CMS_Provisioning, ex, "AddSecuritySettings failed adding security groups.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetString("ErrorProvisioningSecurityGroups"), ex);
		}
		SPRoleDefinition role = null;
		SPRoleDefinition role2 = null;
		SPRoleDefinition role3 = null;
		SPRoleDefinition sPRoleDefinition = null;
		SPRoleDefinition sPRoleDefinition2 = null;
		SPRoleDefinition sPRoleDefinition3 = null;
		try
		{
			SPRoleDefinitionCollection roleDefinitions = rootWeb.RoleDefinitions;
			bool flag = false;
			foreach (SPRoleDefinition item in roleDefinitions)
			{
				if (item.Order != int.MaxValue && item.Order != 0)
				{
					ULS.SendTraceTag(947156340u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Found a role definition '{0}' on site '{1}' which has had an order set to '{2}'", item.Type.ToString(), rootWeb.Url, item.Order.ToString(CultureInfo.InvariantCulture));
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(947156341u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Setting the order of OOB WSS role definitions on site '{0}'", rootWeb.Url);
				sPRoleDefinition = ProvisioningHelper.SetRoleDefinitionOrder(rootWeb, SPRoleType.Contributor, 5);
				sPRoleDefinition2 = ProvisioningHelper.SetRoleDefinitionOrder(rootWeb, SPRoleType.Reader, 6);
				sPRoleDefinition3 = ProvisioningHelper.SetRoleDefinitionOrder(rootWeb, SPRoleType.WebDesigner, 2);
				ProvisioningHelper.SetRoleDefinitionOrder(rootWeb, SPRoleType.Administrator, 1);
				ProvisioningHelper.SetRoleDefinitionOrder(rootWeb, SPRoleType.Guest, 8);
			}
			else
			{
				sPRoleDefinition = roleDefinitions.GetByType(SPRoleType.Contributor);
				sPRoleDefinition2 = roleDefinitions.GetByType(SPRoleType.Reader);
				sPRoleDefinition3 = roleDefinitions.GetByType(SPRoleType.WebDesigner);
			}
			if (rootWeb.Site.CompatibilityLevel < 15)
			{
				role = ProvisioningHelper.AddRoleDefinition(roleDefinitions, Resources.GetString("RoleNameApprover"), Resources.GetString("RoleDescriptionApprover"), SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.ApproveItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.DeleteVersions | SPBasePermissions.CancelCheckout | SPBasePermissions.ManagePersonalViews | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.CreateSSCSite | SPBasePermissions.BrowseDirectories | SPBasePermissions.BrowseUserInfo | SPBasePermissions.AddDelPrivateWebParts | SPBasePermissions.UpdatePersonalWebParts | SPBasePermissions.UseClientIntegration | SPBasePermissions.UseRemoteAPIs | SPBasePermissions.CreateAlerts | SPBasePermissions.EditMyUserInfo, flag ? int.MaxValue : 4);
				role2 = ProvisioningHelper.AddRoleDefinition(roleDefinitions, Resources.GetString("RoleNameHierarchyManager"), Resources.GetString("RoleDescriptionHierarchyManager"), SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.DeleteVersions | SPBasePermissions.CancelCheckout | SPBasePermissions.ManagePersonalViews | SPBasePermissions.ManageLists | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.AddAndCustomizePages | SPBasePermissions.ViewUsageData | SPBasePermissions.CreateSSCSite | SPBasePermissions.ManageSubwebs | SPBasePermissions.ManagePermissions | SPBasePermissions.BrowseDirectories | SPBasePermissions.BrowseUserInfo | SPBasePermissions.AddDelPrivateWebParts | SPBasePermissions.UpdatePersonalWebParts | SPBasePermissions.ManageWeb | SPBasePermissions.UseClientIntegration | SPBasePermissions.UseRemoteAPIs | SPBasePermissions.ManageAlerts | SPBasePermissions.CreateAlerts | SPBasePermissions.EditMyUserInfo | SPBasePermissions.EnumeratePermissions, flag ? int.MaxValue : 3);
				role3 = ProvisioningHelper.AddRoleDefinition(roleDefinitions, Resources.GetString("RoleNameViewer"), Resources.GetString("RoleDescriptionViewer"), SPBasePermissions.ViewListItems | SPBasePermissions.OpenItems | SPBasePermissions.Open | SPBasePermissions.ViewPages, flag ? int.MaxValue : 7);
			}
			else
			{
				using (new ThreadCultureScope(rootWeb))
				{
					role = ProvisioningHelper.AddRoleDefinition(roleDefinitions, "$Resources:cmscore,RoleNameApprover", "$Resources:cmscore,RoleDescriptionApprover", SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.ApproveItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.DeleteVersions | SPBasePermissions.CancelCheckout | SPBasePermissions.ManagePersonalViews | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.CreateSSCSite | SPBasePermissions.BrowseDirectories | SPBasePermissions.BrowseUserInfo | SPBasePermissions.AddDelPrivateWebParts | SPBasePermissions.UpdatePersonalWebParts | SPBasePermissions.UseClientIntegration | SPBasePermissions.UseRemoteAPIs | SPBasePermissions.CreateAlerts | SPBasePermissions.EditMyUserInfo, flag ? int.MaxValue : 4);
					role2 = ProvisioningHelper.AddRoleDefinition(roleDefinitions, "$Resources:cmscore,RoleNameHierarchyManager", "$Resources:cmscore,RoleDescriptionHierarchyManager", SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.DeleteVersions | SPBasePermissions.CancelCheckout | SPBasePermissions.ManagePersonalViews | SPBasePermissions.ManageLists | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.AddAndCustomizePages | SPBasePermissions.ViewUsageData | SPBasePermissions.CreateSSCSite | SPBasePermissions.ManageSubwebs | SPBasePermissions.ManagePermissions | SPBasePermissions.BrowseDirectories | SPBasePermissions.BrowseUserInfo | SPBasePermissions.AddDelPrivateWebParts | SPBasePermissions.UpdatePersonalWebParts | SPBasePermissions.ManageWeb | SPBasePermissions.UseClientIntegration | SPBasePermissions.UseRemoteAPIs | SPBasePermissions.ManageAlerts | SPBasePermissions.CreateAlerts | SPBasePermissions.EditMyUserInfo | SPBasePermissions.EnumeratePermissions, flag ? int.MaxValue : 3);
					role3 = ProvisioningHelper.AddRoleDefinition(roleDefinitions, "$Resources:cmscore,RoleNameViewer", "$Resources:cmscore,RoleDescriptionViewer", SPBasePermissions.ViewListItems | SPBasePermissions.OpenItems | SPBasePermissions.Open | SPBasePermissions.ViewPages, flag ? int.MaxValue : 7);
				}
			}
			ULS.SendTraceTag(876115314u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created security role definitions.");
		}
		catch (Exception ex2)
		{
			ULS.SendExceptionTag(946235952u, ULSCat.msoulscat_CMS_Provisioning, ex2, "AddSecuritySettings failed adding role definitions.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetString("ErrorProvisioningSecurityRoles"), ex2);
		}
		if (rootWeb.Site.CompatibilityLevel >= 15)
		{
			ULS.SendTraceTag(1967267u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Activating ViewFormPagesLocakDown from Publishing feature. CompatibilityLevel:'{0}'", rootWeb.Site.CompatibilityLevel);
			if (rootWeb.Site.Features[FeatureIds.ViewFormPagesLockDown] == null)
			{
				rootWeb.Site.Features.Add(FeatureIds.ViewFormPagesLockDown);
			}
		}
		SPUser sPUser = null;
		try
		{
			string value = new SecurityIdentifier(WellKnownSidType.AuthenticatedUserSid, null).Translate(typeof(NTAccount)).Value;
			sPUser = rootWeb.EnsureUser(value);
			sPGroup.AddUser(sPUser);
		}
		catch (SPException ex3)
		{
			sPUser = null;
			ULS.SendTraceTag(930046325u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Monitorable, "Unable to add Windows-Auth-AllAuthenticatedUsers as an SPUser. This is normal in a non-Windows-Auth case. Exception: '{0}'", ex3.ToString());
		}
		try
		{
			if (rootWeb.Site.WebApplication.UseClaimsAuthentication)
			{
				SPClaim claim = SPAllUserClaimProvider.CreateAuthenticatedUserClaim(authenticated: true);
				string logonName = SPClaimProviderManager.Local.EncodeClaim(claim);
				sPUser = rootWeb.EnsureUser(logonName);
				sPGroup.AddUser(sPUser);
			}
		}
		catch (SPException ex4)
		{
			sPUser = null;
			ULS.SendTraceTag(1731294577u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Monitorable, "Unable to add AllAuthenticatedUsersSid as an SPUser. This is normal in a non-Claims-Auth case. Exception: '{0}'", ex4.ToString());
		}
		try
		{
			SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(sPGroup2);
			sPRoleAssignment.RoleDefinitionBindings.Add(sPRoleDefinition3);
			styleLibrary.BreakRoleInheritance(copyRoleAssignments: true);
			SPRoleAssignmentCollection roleAssignments = styleLibrary.RoleAssignments;
			roleAssignments.Add(sPRoleAssignment);
			ProvisioningHelper.AddRoleAssignment(roleAssignments, sPGroup3, role3, addToCurrentScopeOnly: true);
			ProvisioningHelper.AddRoleAssignment(roleAssignments, sPGroup4, role3, addToCurrentScopeOnly: true);
			ProvisioningHelper.AddRoleAssignment(roleAssignments, sPGroup5, role3, addToCurrentScopeOnly: true);
			ProvisioningHelper.AddRoleAssignment(roleAssignments, sPGroup, role3, addToCurrentScopeOnly: true);
			if (!styleLibraryOnly)
			{
				SPList listByUrl = Store.GetListByUrl(rootWeb, "_catalogs/masterpage");
				SPList listByUrl2 = Store.GetListByUrl(rootWeb, "Notification Pages");
				listByUrl.BreakRoleInheritance(copyRoleAssignments: true);
				quickDeployItemsLists.BreakRoleInheritance(copyRoleAssignments: true);
				listByUrl2.BreakRoleInheritance(copyRoleAssignments: true);
				publishedLinksList.BreakRoleInheritance(copyRoleAssignments: true);
				imagesLibrary.BreakRoleInheritance(copyRoleAssignments: true);
				cacheProfileList.BreakRoleInheritance(copyRoleAssignments: true);
				lroList.BreakRoleInheritance(copyRoleAssignments: false);
				variationLabelsList.BreakRoleInheritance(copyRoleAssignments: true);
				variationRelationshipList.BreakRoleInheritance(copyRoleAssignments: true);
				SPRoleAssignmentCollection roleAssignments2 = rootWeb.RoleAssignments;
				SPRoleAssignmentCollection roleAssignments3 = listByUrl.RoleAssignments;
				SPRoleAssignmentCollection roleAssignments4 = quickDeployItemsLists.RoleAssignments;
				SPRoleAssignmentCollection roleAssignments5 = publishedLinksList.RoleAssignments;
				SPRoleAssignmentCollection roleAssignments6 = imagesLibrary.RoleAssignments;
				SPRoleAssignmentCollection roleAssignments7 = cacheProfileList.RoleAssignments;
				roleAssignments2.Add(sPRoleAssignment);
				roleAssignments3.Add(sPRoleAssignment);
				roleAssignments5.Add(sPRoleAssignment);
				roleAssignments6.Add(sPRoleAssignment);
				ProvisioningHelper.AddRoleAssignment(roleAssignments2, sPGroup3, role2, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments2, sPGroup4, role, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments2, sPGroup5, role3, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments3, sPGroup3, sPRoleDefinition2, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments3, sPGroup4, sPRoleDefinition2, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments3, sPGroup5, role3, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments3, sPGroup, role3, addToCurrentScopeOnly: false);
				ProvisioningHelper.AddRoleAssignment(roleAssignments4, sPGroup6, sPRoleDefinition, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments4, sPGroup, role3, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments5, sPGroup3, sPRoleDefinition2, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments5, sPGroup4, sPRoleDefinition2, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments5, sPGroup5, role3, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments5, sPGroup, role3, addToCurrentScopeOnly: false);
				AddPublishedLinksListSecuritySettings(rootWeb, roleAssignments5, sPRoleDefinition2);
				ProvisioningHelper.AddRoleAssignment(roleAssignments6, sPGroup3, sPRoleDefinition2, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments6, sPGroup4, sPRoleDefinition2, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments6, sPGroup5, role3, addToCurrentScopeOnly: true);
				ProvisioningHelper.AddRoleAssignment(roleAssignments6, sPGroup, role3, addToCurrentScopeOnly: true);
				AddCacheProfileSecuritySettings(roleAssignments7, sPRoleDefinition2);
			}
			ULS.SendTraceTag(876115315u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Set permissions successfully.");
		}
		catch (Exception ex5)
		{
			ULS.SendExceptionTag(946235953u, ULSCat.msoulscat_CMS_Provisioning, ex5, "AddSecuritySettings failed adding role assignments.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetString("ErrorProvisioningSecurityPermissions"), ex5);
		}
	}

	internal static void AddCacheProfileSecuritySettings(SPRoleAssignmentCollection cacheProfileRoleAssignments, SPRoleDefinition readerRole)
	{
		checked
		{
			for (int num = cacheProfileRoleAssignments.Count - 1; num >= 0; num--)
			{
				SPPrincipal member = cacheProfileRoleAssignments[num].Member;
				cacheProfileRoleAssignments.Remove(num);
				ProvisioningHelper.AddRoleAssignment(cacheProfileRoleAssignments, member, readerRole, addToCurrentScopeOnly: true);
			}
		}
	}

	internal static void AddPublishedLinksListSecuritySettings(SPWeb rootWeb, SPRoleAssignmentCollection publishedLinksRoleAssignments, SPRoleDefinition readerRole)
	{
		CommonUtilities.ConfirmNotNull(rootWeb, "rootWeb");
		if (rootWeb.AssociatedMemberGroup != null)
		{
			try
			{
				publishedLinksRoleAssignments.GetAssignmentByPrincipal(rootWeb.AssociatedMemberGroup);
				publishedLinksRoleAssignments.Remove(rootWeb.AssociatedMemberGroup);
				ProvisioningHelper.AddRoleAssignment(publishedLinksRoleAssignments, rootWeb.AssociatedMemberGroup, readerRole, addToCurrentScopeOnly: true);
			}
			catch (ArgumentException)
			{
				ULS.SendTraceTag(124699u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Unable to find the web's members group in the published links list.");
			}
		}
	}

	internal static void ConfigureCacheProfileFieldsInMasterPageGallery(SPList masterPageList, SPList cacheProfilesList)
	{
		SPContentType sPContentType = masterPageList.ContentTypes[masterPageList.ContentTypes.BestMatch(ContentTypeId.PageLayout)];
		string schemaXml = string.Concat("<Field Type=\"Lookup\" DisplayName=\"", Resources.GetString("AuthenticatedCacheProfileFieldName"), "\" Required=\"FALSE\" List=\"", cacheProfilesList.ID, "\" WebId=\"", cacheProfilesList.Lists.Web.ID, "\" ShowField=\"Title\" ID=\"", FieldId.AuthenticatedCacheProfile.ToString(), "\" Name=\"AuthenticatedCacheProfile\" StaticName=\"AuthenticatedCacheProfile\" SourceID=\"http://schemas.microsoft.com/sharepoint/v3\" /> ");
		string schemaXml2 = string.Concat("<Field Type=\"Lookup\" DisplayName=\"", Resources.GetString("AnonymousCacheProfileFieldName"), "\" Required=\"FALSE\" List=\"", cacheProfilesList.ID, "\" WebId=\"", cacheProfilesList.Lists.Web.ID, "\" ShowField=\"Title\" ID=\"", FieldId.AnonymousCacheProfile.ToString(), "\" Name=\"AnonymousCacheProfile\" StaticName=\"AnonymousCacheProfile\" SourceID=\"http://schemas.microsoft.com/sharepoint/v3\" /> ");
		SPField sPField = null;
		SPField sPField2 = null;
		try
		{
			sPField = sPContentType.Fields[FieldId.AuthenticatedCacheProfile];
			sPField2 = sPContentType.Fields[FieldId.AnonymousCacheProfile];
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(926443105u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Adding cache fields to page layouts.");
			bool flag = false;
			try
			{
				sPField = masterPageList.Fields[FieldId.AuthenticatedCacheProfile];
			}
			catch (ArgumentException)
			{
				masterPageList.Fields.AddFieldAsXml(schemaXml, addToDefaultView: false, SPAddFieldOptions.AddFieldInternalNameHint);
				flag = true;
			}
			try
			{
				sPField2 = masterPageList.Fields[FieldId.AnonymousCacheProfile];
			}
			catch (ArgumentException)
			{
				masterPageList.Fields.AddFieldAsXml(schemaXml2, addToDefaultView: false, SPAddFieldOptions.AddFieldInternalNameHint);
				flag = true;
			}
			if (flag)
			{
				masterPageList.Update();
			}
			sPField = masterPageList.Fields[FieldId.AuthenticatedCacheProfile];
			sPField2 = masterPageList.Fields[FieldId.AnonymousCacheProfile];
			sPContentType.Sealed = false;
			sPContentType.FieldLinks.Add(new SPFieldLink(sPField));
			sPContentType.FieldLinks.Add(new SPFieldLink(sPField2));
			sPContentType.Sealed = true;
			sPContentType.Update();
			SPView defaultView = masterPageList.DefaultView;
			if (defaultView != null)
			{
				ULS.SendTraceTag(926443106u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Adding cache fields to page layouts.");
				SPViewFieldCollection viewFields = defaultView.ViewFields;
				ProvisioningHelper.AddFieldToView(masterPageList, FieldId.Contact, viewFields);
				ProvisioningHelper.AddFieldToView(masterPageList, FieldId.Hidden, viewFields);
				ProvisioningHelper.AddFieldToView(masterPageList, FieldId.AssociatedContentType, viewFields);
				defaultView.Update();
			}
			else
			{
				ULS.SendTraceTag(1681404261u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "No default view - not adding cache fields to page layouts.");
			}
		}
	}

	private SPList ConfigureMasterPageGallery(SPList cacheProfiles)
	{
		SPList sPList = null;
		try
		{
			bool updateRequired = false;
			sPList = Store.GetListByUrl(rootWeb, "_catalogs/masterpage");
			if (rootWeb.Site.CompatibilityLevel < 15)
			{
				ProvisioningHelper.EnableStandardVersioningOnList(sPList, ref updateRequired);
				if (!sPList.EnableModeration)
				{
					sPList.EnableModeration = true;
					updateRequired = true;
				}
			}
			else
			{
				ProvisioningHelper.EnableStandardVersioningOnList(sPList, forceCheckout: false, ref updateRequired);
				if (sPList.EnableModeration)
				{
					sPList.EnableModeration = false;
					updateRequired = true;
				}
			}
			if (updateRequired)
			{
				sPList.Update();
			}
			ProvisioningHelper.EnableAllowEveryoneViewItems(sPList);
			ConfigureCacheProfileFieldsInMasterPageGallery(sPList, cacheProfiles);
			SPFolder rootFolder = sPList.RootFolder;
			ProvisioningHelper.AddFolder(rootFolder, "Editing Menu");
			pageLayoutCollection = pubSite.GetPageLayouts(excludeObsolete: false);
			BlockDeletionOfInUseItemsEventReceiver.RegisterIfNeeded(pageLayoutCollection.LayoutsDocumentLibrary);
			RemoveWssMasterPageFromNewMenu(sPList);
			ULS.SendTraceTag(879847284u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Master Page Gallery configured.");
			return sPList;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946235954u, ULSCat.msoulscat_CMS_Provisioning, ex, "ConfigureMasterPageGallery failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningLibrary", "_catalogs/masterpage"), ex);
		}
	}

	private static void RemoveWssMasterPageFromNewMenu(SPList masterPageList)
	{
		SPContentTypeId contentTypeId = new SPContentTypeId("0x010105");
		CommonUtilities.RemoveContentTypeFromMasterPageGalleryNewMenu(masterPageList, contentTypeId);
	}

	private SPList UnconfigureMasterPageGallery()
	{
		SPList sPList = null;
		try
		{
			sPList = Store.GetListByUrl(rootWeb, "_catalogs/masterpage");
			BlockDeletionOfInUseItemsEventReceiver.Unregister(sPList);
			return sPList;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946235955u, ULSCat.msoulscat_CMS_Provisioning, ex, "UnconfigureMasterPageGallery failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorUnprovisioningLibrary", "_catalogs/masterpage"), ex);
		}
	}

	private void CreateDocumentsDocumentLibrary(SPList approvalTaskList)
	{
		string text = Resources.GetString(ResourceFileType.Templates, "ListNameRootDocuments");
		SPList sPList = null;
		try
		{
			SPListCollection lists = rootWeb.Lists;
			bool newListCreated = false;
			bool updateRequired = false;
			sPList = ProvisioningHelper.AddList(lists, "SiteCollectionDocuments", "$Resources:cmscore,ListNameRootDocuments;", "$Resources:cmscore,ListDescriptionRootDocuments;", WssFeatureIds.DocumentLibrary, null, SPListTemplateType.DocumentLibrary, out newListCreated);
			ProvisioningHelper.EnableFolderCreationOnList(sPList, ref updateRequired);
			if (sPList.AllowDeletion)
			{
				sPList.AllowDeletion = false;
				updateRequired = true;
			}
			if (newListCreated)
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
			if (updateRequired)
			{
				sPList.Update();
			}
			ProvisioningHelper.AddSchedulingFieldsToDocLib(sPList, rootWeb);
			if (newListCreated)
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
				SetDefaultPagingLimits(defaultView);
				ProvisioningHelper.AddFieldToView(sPList, SPBuiltInFieldId.CheckoutUser, viewFields);
				if (enableSchedulingOnDocuments)
				{
					ProvisioningHelper.AddFieldToView(sPList, FieldId.StartDate, viewFields);
					ProvisioningHelper.AddFieldToView(sPList, FieldId.ExpiryDate, viewFields);
				}
				defaultView.Update();
			}
			else
			{
				ULS.SendTraceTag(1681404262u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "SiteCollectionDocuments doclib doesn't have a view - skipped adding fields to view");
			}
			if (newListCreated)
			{
				if (enableApprovalWorkflowOnDocuments)
				{
					ProvisioningHelper.AssociateApprovalWorkflow(rootWeb.Lists, sPList, approvalTaskList, "__PublishingSiteDocumentsApprovalWorkflowId");
				}
				else
				{
					ProvisioningHelper.DisableApprovalWorkflowOnSubmit(rootWeb, sPList, "__PublishingSiteDocumentsApprovalWorkflowId");
					ULS.SendTraceTag(947288626u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped associating the approval workflow with list '{0}' because the feature parameters indicated it should not be associated.", text);
				}
			}
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(rootWeb);
			if (publishingWeb.SiteCollectionDocumentsListId != sPList.ID)
			{
				publishingWeb.SiteCollectionDocumentsListId = sPList.ID;
				publishingWeb.Update();
			}
			ULS.SendTraceTag(876115317u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' library created", text);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946235956u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateDocumentsDocumentLibrary failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningLibrary", text), ex);
		}
	}

	private SPList CreateImagesDocumentLibrary(SPList approvalTaskList)
	{
		string text = Resources.GetString(ResourceFileType.Templates, "ListNameRootImages");
		SPList sPList = null;
		try
		{
			SPListCollection lists = rootWeb.Lists;
			bool newListCreated = false;
			Guid[] previousVersionFeatureIds = new Guid[1] { WssFeatureIds.DocumentLibrary };
			sPList = ProvisioningHelper.AddList(lists, "SiteCollectionImages", "$Resources:cmscore,ListNameRootImages;", "$Resources:cmscore,ListDescriptionRootImages;", FeatureIds.AssetLibrary, previousVersionFeatureIds, PublishingTemplateType.AssetLibraryTemplateType, out newListCreated);
			bool updateRequired = false;
			ProvisioningHelper.EnableFolderCreationOnList(sPList, ref updateRequired);
			if (sPList.AllowDeletion)
			{
				sPList.AllowDeletion = false;
				updateRequired = true;
			}
			if (!sPList.AllowEveryoneViewItems)
			{
				sPList.AllowEveryoneViewItems = true;
				updateRequired = true;
			}
			if (newListCreated)
			{
				ProvisioningHelper.SetVersioningOnList(sPList, versioningOnImages, ref updateRequired);
				if (enableModerationOnImages != sPList.EnableModeration)
				{
					sPList.EnableModeration = enableModerationOnImages;
					updateRequired = true;
				}
				if (sPList.ForceCheckout != requireCheckoutOnImages)
				{
					sPList.ForceCheckout = requireCheckoutOnImages;
					updateRequired = true;
				}
				if (SPUtility.ContextCompatibilityLevel >= 15)
				{
					ProvisioningHelper.SetListAsSiteAssetsLibrary(sPList, ref updateRequired);
				}
			}
			if (updateRequired)
			{
				sPList.Update();
			}
			ProvisioningHelper.AddSchedulingFieldsToAssetLibrary(ref sPList, rootWeb);
			if (newListCreated)
			{
				if (enableSchedulingOnImages)
				{
					ScheduledItem.RegisterSchedulingEventOnList(sPList);
				}
				else
				{
					ScheduledItem.UpdateHiddenStateOfDateFields(sPList, hiddenValue: true);
				}
			}
			bool flag = false;
			SPView defaultView = sPList.DefaultView;
			if (defaultView != null)
			{
				SPViewFieldCollection viewFields = defaultView.ViewFields;
				flag = SetDefaultPagingLimits(defaultView);
				flag |= ProvisioningHelper.AddFieldToView(sPList, SPBuiltInFieldId.CheckoutUser, viewFields);
				flag |= ProvisioningHelper.AddFieldToView(sPList, SPBuiltInFieldId.ThumbnailOnForm, viewFields);
				flag |= ProvisioningHelper.AddFieldToView(sPList, SPBuiltInFieldId.ImageWidth, viewFields);
				flag |= ProvisioningHelper.AddFieldToView(sPList, SPBuiltInFieldId.ImageHeight, viewFields);
				flag |= ProvisioningHelper.RemoveFieldOnView(sPList, SPBuiltInFieldId.ImageSize, viewFields);
				if (enableSchedulingOnImages)
				{
					flag |= ProvisioningHelper.AddFieldToView(sPList, FieldId.StartDate, viewFields);
					flag |= ProvisioningHelper.AddFieldToView(sPList, FieldId.ExpiryDate, viewFields);
				}
				if (flag)
				{
					defaultView.Update();
				}
			}
			else
			{
				ULS.SendTraceTag(1681404263u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Images doc lib doesn't have a view - skipped adding fields to view");
			}
			if (newListCreated)
			{
				if (enableApprovalWorkflowOnImages)
				{
					ProvisioningHelper.AssociateApprovalWorkflow(rootWeb.Lists, sPList, approvalTaskList, "__PublishingSiteImagesApprovalWorkflowId");
				}
				else
				{
					ProvisioningHelper.DisableApprovalWorkflowOnSubmit(rootWeb, sPList, "__PublishingSiteImagesApprovalWorkflowId");
					ULS.SendTraceTag(947288627u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped associating the approval workflow with list '{0}' because the feature parameters indicated it should not be associated.", text);
				}
			}
			if (SPUtility.ContextCompatibilityLevel >= 15)
			{
				ProvisioningHelper.MarkPublishingFieldsExplicitInAssetLibraryDefaultView(sPList);
			}
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(rootWeb);
			if (publishingWeb.SiteCollectionImagesListId != sPList.ID)
			{
				publishingWeb.SiteCollectionImagesListId = sPList.ID;
				publishingWeb.Update();
			}
			ULS.SendTraceTag(876115318u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' library created", text);
			return sPList;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946235957u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateImagesDocumentLibrary failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningLibrary", text), ex);
		}
	}

	private SPList CreateLROList()
	{
		string text = "Long Running Operation Status";
		SPList sPList = null;
		try
		{
			SPListCollection lists = rootWeb.Lists;
			bool newListCreated = false;
			sPList = ProvisioningHelper.AddList(lists, "Long Running Operation Status", text, "", WssFeatureIds.CustomList, null, SPListTemplateType.GenericList, out newListCreated);
			sPList.Hidden = true;
			sPList.ForceCheckout = false;
			sPList.EnableVersioning = false;
			sPList.EnableFolderCreation = false;
			sPList.AllowDeletion = false;
			sPList.EnableDeployWithDependentList = false;
			sPList.Update();
			ProvisioningHelper.DisableCrawlOnList(sPList);
			if (newListCreated)
			{
				sPList.Fields.Add("Url to Navigate To", SPFieldType.Text, bRequired: false);
				sPList.Fields.Add("Operations Performed", SPFieldType.Integer, bRequired: false);
				sPList.Fields.Add("Url to Retry", SPFieldType.Text, bRequired: false);
				sPList.Fields.Add("Status Description", SPFieldType.Note, bRequired: false);
				sPList.Fields.Add("Status", SPFieldType.Text, bRequired: false);
				sPList.Fields.Add("Time Last Updated", SPFieldType.DateTime, bRequired: false);
				sPList.Fields.Add("Time Started", SPFieldType.DateTime, bRequired: false);
				sPList.Fields.Add("Total number of Operations", SPFieldType.Integer, bRequired: false);
				sPList.Fields.Add("User Name", SPFieldType.Text, bRequired: false);
				sPList.Fields.Add("Wait Message", SPFieldType.Note, bRequired: false);
				sPList.Fields.Add("Errors Encountered", SPFieldType.Note, bRequired: false);
				sPList.Fields.Add("Sucesses Encountered", SPFieldType.Note, bRequired: false);
				sPList.Fields.Add("User Can Cancel", SPFieldType.Boolean, bRequired: false);
				sPList.Fields.Add("User Requested Cancel", SPFieldType.Boolean, bRequired: false);
				sPList.Fields.Add("Redirect When Finished", SPFieldType.Boolean, bRequired: false);
				sPList.Fields.Add("Gears Image", SPFieldType.Text, bRequired: false);
				sPList.Fields.Add("Previous JobId", SPFieldType.Guid, bRequired: false);
				sPList.Fields.Add("Original JobId", SPFieldType.Guid, bRequired: false);
				sPList.Fields.Add("Retry Information", SPFieldType.Note, bRequired: false);
				sPList.Fields.Add("Type Of Job", SPFieldType.Text, bRequired: false);
			}
			ULS.SendTraceTag(862662965u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' list created.", text);
			return sPList;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946235959u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateLROList failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningList", text), ex);
		}
	}

	private SPList CreateQuickDeployItemsList()
	{
		string text = Resources.GetString(ResourceFileType.Templates, "ListNameRootQuickDeployItems");
		SPList sPList = null;
		try
		{
			SPListCollection lists = rootWeb.Lists;
			bool newListCreated = false;
			sPList = ProvisioningHelper.AddList(lists, "Quick Deploy Items", "$Resources:cmscore,ListNameRootQuickDeployItems;", string.Empty, WssFeatureIds.CustomList, null, SPListTemplateType.GenericList, out newListCreated);
			sPList.Hidden = true;
			sPList.ForceCheckout = false;
			sPList.EnableVersioning = false;
			sPList.EnableDeployWithDependentList = false;
			sPList.AllowDeletion = false;
			sPList.Update();
			ProvisioningHelper.DisableCrawlOnList(sPList);
			bool isRequired = true;
			ProvisioningHelper.AddFieldToList(sPList, "JobId", SPFieldType.Guid, isRequired);
			ProvisioningHelper.AddFieldToList(sPList, "ItemUrl", SPFieldType.URL, isRequired);
			ProvisioningHelper.AddFieldToList(sPList, "ItemType", SPFieldType.Integer, isRequired);
			SPField sPField = sPList.Fields["JobId"];
			sPField.Indexed = true;
			sPField.Update();
			ULS.SendTraceTag(862073953u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' list created.", text);
			return sPList;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946235960u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateQuickDeployItemsList failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningList", text), ex);
		}
	}

	private void CreateReportsList()
	{
		ULS.SendTraceTag(909259895u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Begin RootProvisioner.CreateReportsList");
		try
		{
			bool newListCreated = false;
			SPList sPList = ProvisioningHelper.AddList(rootWeb.Lists, "Reports List", "$Resources:cmscore,SmtReportsListName;", "$Resources:cmscore,SmtReportsListDescription;", WssFeatureIds.CustomList, null, SPListTemplateType.GenericList, out newListCreated);
			if (newListCreated)
			{
				sPList.Hidden = false;
				sPList.ForceCheckout = false;
				sPList.EnableVersioning = false;
				sPList.EnableFolderCreation = false;
				sPList.AllowDeletion = false;
				sPList.EnableAttachments = false;
				SPFieldCollection fields = sPList.Fields;
				SPField sPField = sPList.Fields[SPBuiltInFieldId.Title];
				if (sPField == null)
				{
					throw new InvalidOperationException(Resources.GetString("ErrorAccessingFieldAfterListCreation"));
				}
				sPField.Title = ReportsListQueryDisplayName;
				sPField.Update();
				fields.AddFieldAsXml(GetCreateFieldXml("{8C4CFE39-587C-45b0-9754-71810A01C5E2}", "Text", "$Resources:cmscore,ReportsListTitleResourceId", string.Empty, required: false), addToDefaultView: false, SPAddFieldOptions.Default);
				fields.AddFieldAsXml(GetCreateFieldXml("{9A0A9832-8BF1-4de4-A809-C97BD256FBE7}", "Text", "$Resources:cmscore,ReportsListTitleResourceId", string.Empty, required: false), addToDefaultView: false, SPAddFieldOptions.Default);
				fields.AddFieldAsXml(GetCreateFieldXml("{33254558-5F60-43a1-8C30-F02BEE20D03A}", "Text", "$Resources:cmscore,SmtListType", "$Resources:cmscore,SmtReportsListTypeDesc", required: false), addToDefaultView: false, SPAddFieldOptions.Default);
				fields.AddFieldAsXml(GetCreateFieldXml("{0500C41A-0F80-4b01-9892-7C085EB461AB}", "Text", "$Resources:cmscore,SmtCamlQuery", "$Resources:cmscore,SmtReportsQueryDesc", required: true), addToDefaultView: true, SPAddFieldOptions.Default);
				fields.AddFieldAsXml(SPFieldTargetTo.GetCreateFieldAsXml(), addToDefaultView: true, SPAddFieldOptions.Default);
				fields.AddFieldAsXml(GetCreateDescriptionFieldXml(), addToDefaultView: true, SPAddFieldOptions.Default);
				sPList.Update();
				ProvisioningHelper.DisableCrawlOnList(sPList);
				AreaProvisioner.AddOOTBQueries(sPList);
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(rootWeb);
				publishingWeb.SiteCollectionReportsListId = sPList.ID;
				publishingWeb.Update();
				ULS.SendTraceTag(879847286u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' list created.", ReportsListName);
			}
		}
		catch (SPException ex)
		{
			ULS.SendExceptionTag(946235961u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateReportsList failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningList", ReportsListName), ex);
		}
	}

	private static string GetCreateDescriptionFieldXml()
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("Field");
		xmlElement.SetAttribute("ID", FieldId.Description.ToString());
		xmlElement.SetAttribute("Type", "Text");
		xmlElement.SetAttribute("Name", "Description");
		xmlElement.SetAttribute("DisplayName", ReportsListQueryDescription);
		xmlElement.SetAttribute("Required", "FALSE");
		return xmlElement.OuterXml;
	}

	private static string GetCreateFieldXml(string fieldId, string type, string displayName, string description, bool required)
	{
		XmlDocument xmlDocument = new XmlDocument();
		string value = (required ? "TRUE" : "FALSE");
		XmlElement xmlElement = xmlDocument.CreateElement("Field");
		xmlElement.SetAttribute("ID", fieldId);
		xmlElement.SetAttribute("Type", type);
		xmlElement.SetAttribute("DisplayName", displayName);
		xmlElement.SetAttribute("Required", value);
		if (!string.IsNullOrEmpty(description))
		{
			xmlElement.SetAttribute("Description", description);
		}
		return xmlElement.OuterXml;
	}

	private SPList CreateRelationshipList()
	{
		SPList sPList = null;
		ULS.SendTraceTag(879847285u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Begin RootProvisioner.CreateRelationshipList");
		try
		{
			bool newListCreated = false;
			sPList = ProvisioningHelper.AddList(rootWeb.Lists, "Relationships List", "$Resources:cmscore,RelationshipsListName;", "$Resources:cmscore,RelationshipsListDescription;", WssFeatureIds.CustomList, null, SPListTemplateType.GenericList, out newListCreated);
			if (newListCreated)
			{
				sPList.Hidden = true;
				sPList.ForceCheckout = false;
				sPList.EnableVersioning = false;
				sPList.EnableFolderCreation = false;
				sPList.AllowDeletion = false;
				SPFieldCollection fields = sPList.Fields;
				fields.Add("GroupGuid", SPFieldType.Guid, bRequired: true);
				SPField fieldToIndexedAndHiddenFromEditForm = fields["GroupGuid"];
				ProvisioningHelper.SetFieldToIndexedAndHiddenFromEditForm(fieldToIndexedAndHiddenFromEditForm);
				EnsureV5VariationsFields(fields);
				SPField fieldToIndexedAndHiddenFromEditForm2 = fields["Status"];
				ProvisioningHelper.SetFieldToIndexedAndHiddenFromEditForm(fieldToIndexedAndHiddenFromEditForm2);
				SPField fieldToIndexedAndHiddenFromEditForm3 = fields["Label"];
				ProvisioningHelper.SetFieldToIndexedAndHiddenFromEditForm(fieldToIndexedAndHiddenFromEditForm3);
				fields.Add("ObjectID", SPFieldType.URL, bRequired: false);
				fields.Add("ParentAreaID", SPFieldType.URL, bRequired: false);
				fields.Add("Deleted", SPFieldType.Boolean, bRequired: false);
				fields.Add("LastPropagatedSourcePageVersion", SPFieldType.Text, bRequired: false);
				SPField sPField = fields["LastPropagatedSourcePageVersion"];
				sPField.ShowInEditForm = false;
				sPField.Update();
				sPList.Update();
				ProvisioningHelper.DisableCrawlOnList(sPList);
				CreateVariationRootWebRelationshipListItem(sPList);
			}
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(pubSite.RootWeb);
			publishingWeb.VariationRelationshipsListId = sPList.ID;
			ULS.SendTraceTag(909259897u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' list created.", RelationshipsListName);
			return sPList;
		}
		catch (SPException ex)
		{
			ULS.SendExceptionTag(946236001u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateRelationshipList failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningList", RelationshipsListName), ex);
		}
	}

	internal static bool EnsureV5VariationsFields(SPFieldCollection listFields)
	{
		CommonUtilities.ConfirmNotNull(listFields, "listFields");
		bool result = false;
		if (!listFields.ContainsField("Status"))
		{
			ULS.SendTraceTag(73992u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "Creating the Status field for the relationships list");
			listFields.Add("Status", SPFieldType.Integer, bRequired: true);
			result = true;
		}
		if (!listFields.ContainsField("EntryType"))
		{
			ULS.SendTraceTag(73993u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "Creating the Entry type field for the relationships list");
			listFields.Add("EntryType", SPFieldType.Integer, bRequired: false);
			result = true;
		}
		if (!listFields.ContainsField("Label"))
		{
			ULS.SendTraceTag(73994u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "Creating the label id field for the relationships list");
			listFields.Add("Label", SPFieldType.Guid, bRequired: false);
			result = true;
		}
		return result;
	}

	private void CreateNotificationList()
	{
		string text = Resources.GetString(ResourceFileType.Templates, "SchedulingNotificationListDisplayName");
		try
		{
			SPListCollection lists = rootWeb.Lists;
			bool newListCreated = false;
			SPList sPList = ProvisioningHelper.AddList(lists, "Notification Pages", "$Resources:cmscore,SchedulingNotificationListDisplayName;", string.Empty, WssFeatureIds.CustomList, null, SPListTemplateType.GenericList, out newListCreated);
			sPList.Hidden = true;
			sPList.ForceCheckout = false;
			sPList.EnableDeployWithDependentList = false;
			sPList.EnableVersioning = false;
			sPList.EnableFolderCreation = false;
			sPList.AllowDeletion = false;
			ProvisioningHelper.DisableCrawlOnList(sPList);
			if (newListCreated)
			{
				SPFieldCollection fields = sPList.Fields;
				string strXml = string.Format(CultureInfo.InvariantCulture, string.Concat("<Field Type=\"URL\" DisplayName=\"{0}\" Name=\"{0}\" StaticName=\"{0}\" SourceID=\"http://schemas.microsoft.com/sharepoint/v3\" Required=\"FALSE\" ID=\"", FieldId.NotificationListUrl, "\" /> "), new object[1] { "PageURL" });
				string strXml2 = string.Format(CultureInfo.InvariantCulture, string.Concat("<Field Type=\"DateTime\" DisplayName=\"{0}\" Name=\"{0}\" StaticName=\"{0}\" SourceID=\"http://schemas.microsoft.com/sharepoint/v3\" Required=\"FALSE\" Indexed=\"TRUE\" ID=\"", FieldId.NotificationListDeliveryDate, "\" /> "), new object[1] { "DeliveryDate" });
				fields.AddFieldAsXml(strXml);
				fields.AddFieldAsXml(strXml2);
				sPList.Update();
				ULS.SendTraceTag(892887404u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Notification list created.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946236002u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateNotifcationList failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningList", text), ex);
		}
	}

	private SPList CreateVariationLabelsList()
	{
		ULS.SendTraceTag(879847287u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Begin RootProvisioner.CreateVariationLabelsList");
		SPList sPList = null;
		string variationLabelsListName = VariationLabelsListName;
		try
		{
			SPListCollection lists = rootWeb.Lists;
			bool newListCreated = false;
			sPList = ProvisioningHelper.AddList(lists, "Variation Labels", "$Resources:cmscore,VariationLabelsListName;", "$Resources:cmscore,VariationLabelsListDescription;", WssFeatureIds.CustomList, null, SPListTemplateType.GenericList, out newListCreated);
			ULS.SendTraceTag(879847288u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RootProvisioner.CreateVariationLabelsList created List");
			sPList.Hidden = true;
			sPList.ForceCheckout = false;
			sPList.EnableVersioning = false;
			sPList.EnableFolderCreation = false;
			sPList.EnableDeployWithDependentList = false;
			sPList.AllowDeletion = false;
			sPList.Update();
			ProvisioningHelper.DisableCrawlOnList(sPList);
			ULS.SendTraceTag(879847289u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RootProvisioner.CreateVariationLabelsList List updated with basic properties.");
			if (newListCreated)
			{
				bool isRequired = true;
				SPField sPField = sPList.Fields[SPBuiltInFieldId.Title];
				if (sPField == null)
				{
					throw new InvalidOperationException(Resources.GetString("ErrorAccessingFieldAfterListCreation"));
				}
				sPField.Title = "Label";
				sPField.Update();
				SPFieldText sPFieldText = (SPFieldText)ProvisioningHelper.AddFieldToList(sPList, "Flag Control Display Name", SPFieldType.Text, isRequired);
				sPFieldText.MaxLength = 64;
				sPFieldText.Update();
				SPFieldText sPFieldText2 = (SPFieldText)ProvisioningHelper.AddFieldToList(sPList, "Language", SPFieldType.Text, isRequired);
				sPFieldText2.MaxLength = 5;
				sPFieldText2.Update();
				SPFieldText sPFieldText3 = (SPFieldText)ProvisioningHelper.AddFieldToList(sPList, "Locale", SPFieldType.Text, isRequired);
				sPFieldText3.MaxLength = 5;
				sPFieldText3.Update();
				ProvisioningHelper.AddFieldToList(sPList, "Is Source", SPFieldType.Boolean, isRequired);
				SPFieldText sPFieldText4 = (SPFieldText)ProvisioningHelper.AddFieldToList(sPList, "Description", SPFieldType.Text, isRequired);
				sPFieldText4.MaxLength = 255;
				sPFieldText4.Update();
				SPFieldChoice sPFieldChoice = (SPFieldChoice)ProvisioningHelper.AddFieldToList(sPList, "Hierarchy Creation Mode", SPFieldType.Choice, isRequired);
				sPFieldChoice.Choices.Clear();
				sPFieldChoice.Choices.Add("Publishing Sites and All Pages");
				sPFieldChoice.Choices.Add("Publishing Sites Only");
				sPFieldChoice.Choices.Add("Root Sites Only");
				sPFieldChoice.EditFormat = SPChoiceFormatType.Dropdown;
				sPFieldChoice.Update();
				ProvisioningHelper.AddFieldToList(sPList, "Hierarchy Is Created", SPFieldType.Boolean, isRequired);
				ProvisioningHelper.AddFieldToList(sPList, "Top Web URL", SPFieldType.URL, isRequired);
				UpgradeVariationLabelsList(sPList);
			}
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(pubSite.RootWeb);
			publishingWeb.VariationLabelsListId = sPList.ID;
			ULS.SendTraceTag(862662967u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' list created.", variationLabelsListName);
			return sPList;
		}
		catch (SPException ex)
		{
			ULS.SendExceptionTag(946236003u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateVariationLabelsList failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningLibrary", variationLabelsListName), ex);
		}
	}

	internal static bool UpgradeVariationLabelsList(SPList varLabelList)
	{
		if (varLabelList == null)
		{
			return false;
		}
		SPField sPField = ProvisioningHelper.AddFieldToList(varLabelList, "NotificationMode", SPFieldType.Boolean, isRequired: true);
		if (sPField != null)
		{
			sPField.DefaultValue = "1";
			sPField.Update();
			return true;
		}
		return false;
	}

	private void CreateReusableTextList()
	{
		string reusableTextListName = ReusableTextListName;
		try
		{
			SPListCollection lists = rootWeb.Lists;
			bool newListCreated = false;
			bool updateRequired = false;
			SPList sPList = ProvisioningHelper.AddList(lists, ReusableTextListUrlName, "$Resources:cmscore,ReusableTextListName;", "$Resources:cmscore,ReusableTextListDescription;", WssFeatureIds.CustomList, null, SPListTemplateType.GenericList, out newListCreated);
			if (sPList.AllowDeletion)
			{
				sPList.AllowDeletion = false;
				updateRequired = true;
			}
			if (newListCreated)
			{
				ProvisioningHelper.SetVersioningOnList(sPList, versioningOnReusableContent, ref updateRequired);
				if (sPList.EnableModeration != enableModerationOnReusableContent)
				{
					sPList.EnableModeration = enableModerationOnReusableContent;
					updateRequired = true;
				}
			}
			ProvisioningHelper.EnableMultipleContentTypesOnList(sPList, ref updateRequired);
			if (sPList.EnableAttachments)
			{
				sPList.EnableAttachments = false;
				updateRequired = true;
			}
			ProvisioningHelper.EnableFolderCreationOnList(sPList, ref updateRequired);
			if (updateRequired)
			{
				sPList.Update();
			}
			ProvisioningHelper.DisableCrawlOnList(sPList);
			SPContentType contentType = CommonUtilities.GetContentType(rootWeb, ContentTypeId.ReusableText);
			SPContentType contentType2 = CommonUtilities.GetContentType(rootWeb, ContentTypeId.ReusableHtml);
			SPContentType contentType3 = CommonUtilities.GetContentType(rootWeb, SPBuiltInContentTypeId.Folder);
			if (newListCreated)
			{
				ProvisioningHelper.ReplaceAllContentTypesOnList(sPList, contentType2);
			}
			else
			{
				ProvisioningHelper.AddContentTypeToList(sPList, contentType2);
			}
			ProvisioningHelper.AddContentTypeToList(sPList, contentType);
			ProvisioningHelper.AddContentTypeToList(sPList, contentType3);
			CreateReusableContentExamples(sPList);
			SPField sPField = sPList.Fields[SPBuiltInFieldId.DocIcon];
			SPField sPField2 = sPList.Fields[SPBuiltInFieldId.Title];
			SPField sPField3 = sPList.Fields[SPBuiltInFieldId.LinkTitle];
			SPField sPField4 = sPList.Fields[SPBuiltInFieldId.Comments];
			SPField fieldByInternalName = sPList.Fields.GetFieldByInternalName("ContentCategory");
			SPField fieldByInternalName2 = sPList.Fields.GetFieldByInternalName("AutomaticUpdate");
			SPField fieldByInternalName3 = sPList.Fields.GetFieldByInternalName("ShowInRibbon");
			SPField fieldByInternalName4 = sPList.Fields.GetFieldByInternalName("ReusableText");
			SPField fieldByInternalName5 = sPList.Fields.GetFieldByInternalName("ReusableHtml");
			string text = "<GroupBy Collapse=\"FALSE\"><FieldRef Name=\"" + fieldByInternalName.InternalName + "\" /></GroupBy><OrderBy><FieldRef Name=\"" + sPField2.InternalName + "\" /></OrderBy>";
			bool bPaged = true;
			if (newListCreated)
			{
				SPView defaultView = sPList.DefaultView;
				defaultView.Query = text;
				defaultView.ViewFields.DeleteAll();
				defaultView.ViewFields.Add(sPField.InternalName);
				defaultView.ViewFields.Add(sPField3.InternalName);
				defaultView.ViewFields.Add(fieldByInternalName.InternalName);
				defaultView.ViewFields.Add(fieldByInternalName3.InternalName);
				defaultView.ViewFields.Add(fieldByInternalName2.InternalName);
				defaultView.ViewFields.Add(sPField4.InternalName);
				defaultView.Update();
			}
			SPView sPView = null;
			try
			{
				sPView = sPList.Views[ReusableTextContentPreviewViewName];
			}
			catch (ArgumentException)
			{
				sPView = null;
			}
			if (sPView == null)
			{
				StringCollection stringCollection = new StringCollection();
				stringCollection.Add(sPField.InternalName);
				stringCollection.Add(sPField3.InternalName);
				stringCollection.Add(fieldByInternalName3.InternalName);
				stringCollection.Add(fieldByInternalName2.InternalName);
				stringCollection.Add(sPField4.InternalName);
				stringCollection.Add(fieldByInternalName4.InternalName);
				stringCollection.Add(fieldByInternalName5.InternalName);
				string reusableListViewNameResourceToken = ProvisioningHelper.GetReusableListViewNameResourceToken("ReusableTextContentPreviewViewName");
				sPList.Views.Add(reusableListViewNameResourceToken, stringCollection, text, 200u, bPaged, bMakeViewDefault: true);
			}
			SPView sPView2 = null;
			try
			{
				sPView2 = sPList.Views[ReusableTextAutomaticUpdateEnabledViewName];
			}
			catch (ArgumentException)
			{
				sPView2 = null;
			}
			if (sPView2 == null)
			{
				StringCollection stringCollection2 = new StringCollection();
				stringCollection2.Add(sPField.InternalName);
				stringCollection2.Add(sPField3.InternalName);
				stringCollection2.Add(fieldByInternalName3.InternalName);
				stringCollection2.Add(fieldByInternalName2.InternalName);
				stringCollection2.Add(sPField4.InternalName);
				stringCollection2.Add(fieldByInternalName4.InternalName);
				stringCollection2.Add(fieldByInternalName5.InternalName);
				string strQuery = text + "<Where><Eq><FieldRef Name=\"" + fieldByInternalName2.InternalName + "\" /><Value Type=\"Boolean\">1</Value></Eq></Where>";
				string reusableListViewNameResourceToken2 = ProvisioningHelper.GetReusableListViewNameResourceToken("ReusableTextAutomaticUpdateEnabledViewName");
				sPList.Views.Add(reusableListViewNameResourceToken2, stringCollection2, strQuery, 200u, bPaged, bMakeViewDefault: false);
			}
			SPView sPView3 = null;
			try
			{
				sPView3 = sPList.Views[ReusableTextAutomaticUpdateDisabledViewName];
			}
			catch (ArgumentException)
			{
				sPView3 = null;
			}
			if (sPView3 == null)
			{
				StringCollection stringCollection3 = new StringCollection();
				stringCollection3.Add(sPField.InternalName);
				stringCollection3.Add(sPField3.InternalName);
				stringCollection3.Add(fieldByInternalName3.InternalName);
				stringCollection3.Add(fieldByInternalName2.InternalName);
				stringCollection3.Add(sPField4.InternalName);
				stringCollection3.Add(fieldByInternalName4.InternalName);
				stringCollection3.Add(fieldByInternalName5.InternalName);
				string strQuery2 = text + "<Where><Eq><FieldRef Name=\"" + fieldByInternalName2.InternalName + "\" /><Value Type=\"Boolean\">0</Value></Eq></Where>";
				string reusableListViewNameResourceToken3 = ProvisioningHelper.GetReusableListViewNameResourceToken("ReusableTextAutomaticUpdateDisabledViewName");
				sPList.Views.Add(reusableListViewNameResourceToken3, stringCollection3, strQuery2, 200u, bPaged, bMakeViewDefault: false);
			}
			BlockDeletionOfInUseItemsEventReceiver.RegisterIfNeeded(sPList);
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(rootWeb);
			if (publishingWeb.SiteCollectionReusableContentListId != sPList.ID)
			{
				publishingWeb.SiteCollectionReusableContentListId = sPList.ID;
				publishingWeb.Update();
			}
			ULS.SendTraceTag(879847290u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' list created.", reusableTextListName);
		}
		catch (Exception ex4)
		{
			ULS.SendExceptionTag(946236004u, ULSCat.msoulscat_CMS_Provisioning, ex4, "CreateReusableTextList failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningLibrary", reusableTextListName), ex4);
		}
	}

	internal static void CreateReusableContentExamples(SPList list)
	{
		bool hasCopyrightExample = false;
		bool hasBylineExample = false;
		bool hasQuoteExample = false;
		string copyrightTitle = Resources.GetString("ReusableContentCopyrightExampleTitle");
		string bylineTitle = Resources.GetString("ReusableContentBylineExampleTitle");
		string quoteTitle = Resources.GetString("ReusableContentQuoteExampleTitle");
		ContentIterator ci = new ContentIterator();
		ci.ProcessListItems(list, delegate(SPListItem item)
		{
			string title = item.Title;
			if (title == copyrightTitle)
			{
				hasCopyrightExample = true;
			}
			else if (title == bylineTitle)
			{
				hasBylineExample = true;
			}
			else if (title == quoteTitle)
			{
				hasQuoteExample = true;
			}
			if (hasBylineExample && hasCopyrightExample && hasQuoteExample)
			{
				ci.Cancel = true;
			}
		}, (SPListItem item, Exception e) => true);
		if (!hasCopyrightExample)
		{
			CreateReusableExampleListItem(list, copyrightTitle, Resources.GetString("ReusableContentCopyrightExampleHtml"));
		}
		if (!hasBylineExample)
		{
			CreateReusableExampleListItem(list, bylineTitle, Resources.GetString("ReusableContentBylineExampleHtml"));
		}
		if (!hasQuoteExample)
		{
			CreateReusableExampleListItem(list, quoteTitle, Resources.GetString("ReusableContentQuoteExampleHtml"));
		}
		if (hasBylineExample || hasCopyrightExample || hasQuoteExample)
		{
			list.Update();
		}
	}

	private static void CreateReusableExampleListItem(SPList list, string title, string html)
	{
		SPListItem sPListItem = list.AddItem();
		sPListItem[SPBuiltInFieldId.ContentTypeId] = ContentTypeId.ReusableHtml;
		sPListItem[SPBuiltInFieldId.Title] = title;
		sPListItem["ShowInRibbon"] = true;
		sPListItem["ReusableHtml"] = html;
		SPModerationInformation moderationInformation = sPListItem.ModerationInformation;
		if (moderationInformation != null)
		{
			moderationInformation.Status = SPModerationStatusType.Approved;
		}
		sPListItem.Update();
	}

	internal SPList CreatePublishedLinksList()
	{
		string publishedLinksListName = PublishedLinksListName;
		try
		{
			SPListCollection lists = rootWeb.Lists;
			bool newListCreated = false;
			bool updateRequired = false;
			SPList sPList = ProvisioningHelper.AddList(lists, PublishedLinksListUrlName, "$Resources:cmscore,PublishedLinksListName;", "$Resources:cmscore,PublishingListDescriptionPublishedLinks;", WssFeatureIds.CustomList, null, SPListTemplateType.GenericList, out newListCreated);
			if (sPList.AllowDeletion)
			{
				sPList.AllowDeletion = false;
				updateRequired = true;
			}
			if (newListCreated)
			{
				ProvisioningHelper.SetVersioningOnList(sPList, ProvisioningHelper.VersioningSettings.Major, ref updateRequired);
				if (sPList.EnableModeration)
				{
					sPList.EnableModeration = false;
					updateRequired = true;
				}
			}
			ProvisioningHelper.EnableMultipleContentTypesOnList(sPList, ref updateRequired);
			if (sPList.EnableAttachments)
			{
				sPList.EnableAttachments = false;
				updateRequired = true;
			}
			ProvisioningHelper.EnableFolderCreationOnList(sPList, ref updateRequired);
			if (!sPList.Hidden)
			{
				sPList.Hidden = true;
				updateRequired = true;
			}
			if (updateRequired)
			{
				sPList.Update();
			}
			ProvisioningHelper.DisableCrawlOnList(sPList);
			SPContentType contentType = CommonUtilities.GetContentType(rootWeb, ContentTypeId.PublishedLink);
			SPContentType contentType2 = CommonUtilities.GetContentType(rootWeb, SPBuiltInContentTypeId.Folder);
			if (newListCreated)
			{
				ProvisioningHelper.ReplaceAllContentTypesOnList(sPList, contentType);
			}
			else
			{
				ProvisioningHelper.AddContentTypeToList(sPList, contentType);
			}
			ProvisioningHelper.AddContentTypeToList(sPList, contentType2);
			if (newListCreated)
			{
				SPField sPField = sPList.Fields[SPBuiltInFieldId.Title];
				SPField sPField2 = sPList.Fields[SPBuiltInFieldId.LinkTitle];
				SPField sPField3 = sPList.Fields[FieldId.PublishedLinksUrl];
				string query = "<OrderBy><FieldRef Name=\"" + sPField.InternalName + "\" /></OrderBy>";
				SPView defaultView = sPList.DefaultView;
				defaultView.Query = query;
				defaultView.ViewFields.DeleteAll();
				defaultView.ViewFields.Add(sPField2.InternalName);
				defaultView.ViewFields.Add(sPField3.InternalName);
				defaultView.Update();
			}
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(rootWeb);
			if (publishingWeb.PublishedLinksListId != sPList.ID)
			{
				publishingWeb.PublishedLinksListId = sPList.ID;
				publishingWeb.Update();
			}
			ULS.SendTraceTag(2020568938u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' list created.", publishedLinksListName);
			return sPList;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(2020569191u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreatePublishedLinksList failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningLibrary", publishedLinksListName), ex);
		}
	}

	private SPList CreateCacheProfilesList()
	{
		string text = Resources.GetString(ResourceFileType.Templates, "ListNameRootCacheProfiles");
		SPList sPList = null;
		try
		{
			SPListCollection lists = rootWeb.Lists;
			bool newListCreated = false;
			bool updateRequired = false;
			sPList = ProvisioningHelper.AddList(lists, "Cache Profiles", "$Resources:cmscore,ListNameRootCacheProfiles;", "$Resources:cmscore,ListDescriptionRootCacheProfiles;", WssFeatureIds.CustomList, null, SPListTemplateType.GenericList, out newListCreated);
			if (!sPList.Hidden)
			{
				sPList.Hidden = true;
				updateRequired = true;
			}
			if (sPList.ForceCheckout)
			{
				sPList.ForceCheckout = false;
				updateRequired = true;
			}
			if (sPList.EnableVersioning)
			{
				sPList.EnableVersioning = false;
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
			if (sPList.EnableFolderCreation)
			{
				sPList.EnableFolderCreation = false;
				updateRequired = true;
			}
			ProvisioningHelper.EnableAllowEveryoneViewItems(sPList);
			ProvisioningHelper.EnableMultipleContentTypesOnList(sPList, ref updateRequired);
			ProvisioningHelper.DisableCrawlOnList(sPList);
			SPContentType contentType = CommonUtilities.GetContentType(rootWeb, ContentTypeId.PageOutputCache);
			if (newListCreated)
			{
				ProvisioningHelper.ReplaceAllContentTypesOnList(sPList, contentType);
			}
			else
			{
				ProvisioningHelper.AddContentTypeToList(sPList, contentType);
			}
			if (updateRequired)
			{
				sPList.Update();
			}
			ULS.SendTraceTag(862073954u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' list created.", text);
			bool itemDisabledExists = false;
			bool itemPublicInternetExists = false;
			bool itemExtranetExists = false;
			bool itemIntranetExists = false;
			SPList sPList2 = sPList.Lists[sPList.ID];
			SPListItem publicProfile = null;
			ContentIterator ci = new ContentIterator();
			ci.ProcessListItems(sPList2, delegate(SPListItem item)
			{
				if (string.Compare((string)item[FieldId.Title], Resources.GetString("DisabledCacheProfileName"), StringComparison.OrdinalIgnoreCase) == 0)
				{
					itemDisabledExists = true;
				}
				else if (string.Compare((string)item[FieldId.Title], Resources.GetString("PublicCacheProfileName"), StringComparison.OrdinalIgnoreCase) == 0)
				{
					publicProfile = item;
					itemPublicInternetExists = true;
				}
				else if (string.Compare((string)item[FieldId.Title], Resources.GetString("ExtranetCacheProfileName"), StringComparison.OrdinalIgnoreCase) == 0)
				{
					itemExtranetExists = true;
				}
				else if (string.Compare((string)item[FieldId.Title], Resources.GetString("IntranetCacheProfileName"), StringComparison.OrdinalIgnoreCase) == 0)
				{
					itemIntranetExists = true;
				}
				if (itemDisabledExists && itemPublicInternetExists && itemExtranetExists && itemIntranetExists)
				{
					ci.Cancel = true;
				}
			}, (SPListItem item, Exception e) => true);
			if (!itemDisabledExists)
			{
				SPListItem sPListItem = sPList2.AddItem();
				sPListItem[FieldId.Title] = Resources.GetString("DisabledCacheProfileName");
				sPListItem[FieldId.CacheEnabled] = false;
				sPListItem[FieldId.CacheCacheability] = HttpCacheability.Private.ToString();
				sPListItem[FieldId.CacheDisplayDescription] = Resources.GetString("DisabledCacheProfileDescription");
				sPListItem[FieldId.CacheAuthenticatedUse] = true;
				sPListItem.Update();
			}
			if (!itemPublicInternetExists)
			{
				SPListItem sPListItem2 = sPList2.AddItem();
				sPListItem2[FieldId.Title] = Resources.GetString("PublicCacheProfileName");
				sPListItem2[FieldId.CacheDuration] = 180;
				sPListItem2[FieldId.CacheEnabled] = true;
				sPListItem2[FieldId.CacheCacheability] = HttpCacheability.ServerAndPrivate.ToString();
				sPListItem2[FieldId.CachePerformAclCheck] = false;
				sPListItem2[FieldId.CacheCheckForChanges] = false;
				sPListItem2[FieldId.CacheVaryByParam] = "";
				sPListItem2[FieldId.CacheVaryByCustom] = "Browser";
				sPListItem2[FieldId.CacheDisplayDescription] = Resources.GetString("PublicCacheProfileDescription");
				sPListItem2[FieldId.CacheAuthenticatedUse] = false;
				sPListItem2.Update();
			}
			else
			{
				ULS.SendTraceTag(913799790u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Updating public internet profile.");
				publicProfile[FieldId.CacheCacheability] = HttpCacheability.ServerAndPrivate.ToString();
				publicProfile[FieldId.CacheVaryByCustom] = "Browser";
				publicProfile.Update();
				ULS.SendTraceTag(913799791u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Updated public internet profile.");
			}
			if (!itemExtranetExists)
			{
				SPListItem sPListItem3 = sPList2.AddItem();
				sPListItem3[FieldId.Title] = Resources.GetString("ExtranetCacheProfileName");
				sPListItem3[FieldId.CacheDuration] = 180;
				sPListItem3[FieldId.CacheCacheability] = HttpCacheability.ServerAndPrivate.ToString();
				sPListItem3[FieldId.CacheEnabled] = true;
				sPListItem3[FieldId.CachePerformAclCheck] = true;
				sPListItem3[FieldId.CacheCheckForChanges] = false;
				sPListItem3[FieldId.CacheVaryByParam] = "";
				sPListItem3[FieldId.CacheVaryByCustom] = "Browser";
				sPListItem3[FieldId.CacheVaryByRights] = true;
				sPListItem3[FieldId.CacheDisplayDescription] = Resources.GetString("ExtranetCacheProfileDescription");
				sPListItem3[FieldId.CacheAuthenticatedUse] = true;
				sPListItem3.Update();
			}
			if (!itemIntranetExists)
			{
				SPListItem sPListItem4 = sPList2.AddItem();
				sPListItem4[FieldId.Title] = Resources.GetString("IntranetCacheProfileName");
				sPListItem4[FieldId.CacheDuration] = 180;
				sPListItem4[FieldId.CacheCacheability] = HttpCacheability.ServerAndPrivate.ToString();
				sPListItem4[FieldId.CacheEnabled] = true;
				sPListItem4[FieldId.CachePerformAclCheck] = true;
				sPListItem4[FieldId.CacheCheckForChanges] = true;
				sPListItem4[FieldId.CacheVaryByParam] = "";
				sPListItem4[FieldId.CacheVaryByCustom] = "Browser";
				sPListItem4[FieldId.CacheVaryByRights] = true;
				sPListItem4[FieldId.CacheDisplayDescription] = Resources.GetString("IntranetCacheProfileDescription");
				sPListItem4[FieldId.CacheAuthenticatedUse] = true;
				sPListItem4.Update();
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946236005u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateCacheProfilesList failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningList", text), ex);
		}
		return sPList;
	}

	internal static SPListItem CreateVariationRootWebRelationshipListItem(SPList relationshipList)
	{
		ULS.SendTraceTag(879847472u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Begin RootProvisioner.CreateVariationRootWebRelationshipListItem");
		SPListItem result = RelationshipListUtility.AddRelationshipListEntry(relationshipList, RelationshipListUtility.VariationRootWebGroupGuid, RelationshipType.SPWeb);
		ULS.SendTraceTag(879847473u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "End RootProvisioner.CreateVariationRootWebRelationshipListItem");
		return result;
	}

	private void CreateConsoleXmlFiles()
	{
		try
		{
			ULS.SendTraceTag(909259898u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Begin CreateConsoleXmlFiles process");
			SPList layoutsDocumentLibrary = PageLayoutCollection.LayoutsDocumentLibrary;
			SPFolder rootFolder = layoutsDocumentLibrary.RootFolder;
			SPFolder subFolder = SPFolderHierarchy.GetSubFolder(rootFolder, "Editing Menu", fEnsure: false);
			ULS.SendTraceTag(913799792u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Begin Uploading Custom Console XML Files");
			ProvisioningHelper.AddOrReplaceFileInFolder(subFolder, "CustomEditingMenu.xml", "<?xml version=\"1.0\" encoding=\"utf-8\" ?>\r\n        <Console>\r\n        </Console>", allowReplace: false);
			ProvisioningHelper.AddOrReplaceFileInFolder(subFolder, "CustomQuickAccess.xml", "<?xml version=\"1.0\" encoding=\"utf-8\" ?>\r\n        <Console>\r\n        </Console>", allowReplace: false);
			ProvisioningHelper.AddOrReplaceFileInFolder(subFolder, "CustomSiteAction.xml", "<?xml version=\"1.0\" encoding=\"utf-8\" ?>\r\n        <Console>\r\n        </Console>", allowReplace: false);
			ProvisioningHelper.AddOrReplaceFileInFolder(subFolder, "RTE2ToolbarExtension.xml", "<?xml version=\"1.0\" encoding=\"utf-8\" ?>\r\n            <RTE2ToolbarExtensions>\r\n        </RTE2ToolbarExtensions>", allowReplace: false);
			ULS.SendTraceTag(862073957u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created console XML files successfully.");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(879847476u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Could not create console XML files successfully.");
			ULS.SendExceptionTag(946236006u, ULSCat.msoulscat_CMS_Provisioning, ex, "CreateConsoleXmlFiles failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("UnexpectedConsoleXmlProvisioningError"), ex);
		}
	}
}
