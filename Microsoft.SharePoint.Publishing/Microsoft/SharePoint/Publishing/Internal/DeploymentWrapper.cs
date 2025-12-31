using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.Xml;
using BihConsumerInterop;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal;

internal class DeploymentWrapper
{
	public delegate void ImportCallBackEventHandler(object sender, SPObjectImportedEventArgs e);

	public delegate void ImportErrorCallBackHandler(object sender, SPDeploymentErrorEventArgs e);

	public delegate void ExportProgressUpdatedCallBackHandler(object sender, SPDeploymentEventArgs e);

	private struct ModifyField
	{
		public Guid fieldId;

		public string propertyName;

		public string newValue;
	}

	private const string PagePropertyVariationGroupID = "PublishingVariationGroupID";

	private const string PagePropertyVariationRelationshipLinkFieldID = "PublishingVariationRelationshipLinkFieldID";

	private const string PagePropertyPublishingPageLayout = "PublishingPageLayout";

	private const string WebsSelectExprFormat = "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPWeb']/deployment:Web";

	private const string FilesSelectExprFormat = "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPFile']/deployment:File";

	private const string FileSelectExprFormat = "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPFile']/deployment:File[@Url=\"{0}\"]";

	private const string ListItemsSelectExprFormat = "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPListItem']/deployment:ListItem";

	private const string ListItemSelectExprFormat = "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPListItem']/deployment:ListItem[@FileUrl=\"{0}\"]";

	private const string NodesBasedOnParentIdSelectExprFormat = "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPListItem' and @ParentId='{0}']";

	private const string FileVersionSelectExprFormat = "./deployment:Versions/deployment:File[@Version=\"{0}\"]";

	private const string ListItemVersionSelectExprFormat = "./deployment:Versions/deployment:ListItem[@Version=\"{0}\"]";

	private const string ListItemVersionItemSelectExprFormat = "./deployment:Versions/deployment:ListItem";

	private const string ManifestSelectFormat = "//systemdata:SystemData/systemdata:ManifestFiles";

	private const string RootObjectSelectExprFormat = "//rootobjectmap:RootObjects/rootobjectmap:RootObject";

	private const string SPObjectsSelectExprFormat = "//deployment:SPObjects";

	private const string SPObjectSelectExprFormat = "//deployment:SPObjects/deployment:SPObject";

	private const string SingleFileSPObjectSelectExprFormat = "//deployment:SPObjects/deployment:SPObject[@Url=\"{0}\"][@ObjectType=\"SPFile\"]";

	private const string SingleItemSPObjectSelectExprFormat = "//deployment:SPObjects/deployment:SPObject[@Url=\"{0}\"][@ObjectType=\"SPListItem\"]";

	private const string LevelAttributeName = "Level";

	private SPSite site;

	private SPList list;

	private PublishingWeb targetArea;

	private SPList targetList;

	private ObjectSerializer copyDestSmtObject;

	private StringCollection importSourcePageUrls = new StringCollection();

	private StringCollection importSourcePageLayoutUrls = new StringCollection();

	private StringCollection importSourcePageDependencies = new StringCollection();

	private StringCollection importListItemUrls = new StringCollection();

	private Hashtable targetPageUrlMap = new Hashtable();

	private Hashtable targetFolderServerRelativeUrlMap = new Hashtable();

	private bool copyOrMoveRequiresVariationsCleanup = true;

	private bool persistDocId;

	private bool clearVariationFields;

	private bool sourcePageNodeFound;

	private bool sourceItemNodeFound;

	private string importSourcePageUrl;

	private string importSourcePageLayoutUrl;

	private string importSourceLabelServerRelativeUrl;

	private Guid exportSourcePagePagesListID;

	private string importDestPageUrl;

	private string importDestPageName;

	private string importDestUniqueId;

	private string importDestPageTargetParentUrl;

	private string importDestWebServerRelativeUrl;

	private static readonly object EventCallBack = new object();

	private static readonly object EventError = new object();

	private static readonly object EventProgressUpdated = new object();

	private EventHandlerList deployEvents = new EventHandlerList();

	private static ModifyField[] ratingsProperties = new ModifyField[6]
	{
		new ModifyField
		{
			fieldId = FieldId.RatedBy,
			propertyName = "RatedBy",
			newValue = string.Empty
		},
		new ModifyField
		{
			fieldId = FieldId.Ratings,
			propertyName = "Ratings",
			newValue = string.Empty
		},
		new ModifyField
		{
			fieldId = FieldId.AverageRatings,
			propertyName = "AverageRating",
			newValue = "0"
		},
		new ModifyField
		{
			fieldId = FieldId.RatingsCount,
			propertyName = "RatingCount",
			newValue = "0"
		},
		new ModifyField
		{
			fieldId = FieldId.LikedBy,
			propertyName = "LikedBy",
			newValue = string.Empty
		},
		new ModifyField
		{
			fieldId = FieldId.LikesCount,
			propertyName = "LikesCount",
			newValue = "0"
		}
	};

	private bool updateWebPartsInitialized;

	private bool updateWebParts;

	internal EventHandlerList Events => deployEvents;

	internal bool IsMoveItemsOutOfSomeVariationHierarchy => copyOrMoveRequiresVariationsCleanup;

	private bool UpdateWebParts
	{
		get
		{
			if (!updateWebPartsInitialized)
			{
				CommonUtilities.RunWithElevatedSiteAndWebEx(site, site.RootWeb, allowUnsafeUpdates: false, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool newUserToken)
				{
					using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(elevatedSite);
					updateWebParts = variationSettings.UpdateWebParts;
				});
				updateWebPartsInitialized = true;
			}
			return updateWebParts;
		}
		set
		{
			updateWebParts = value;
			updateWebPartsInitialized = true;
		}
	}

	public event ImportCallBackEventHandler PrimeCallBack
	{
		add
		{
			Events.AddHandler(EventCallBack, value);
		}
		remove
		{
			Events.RemoveHandler(EventCallBack, value);
		}
	}

	public event ImportErrorCallBackHandler PrimeImportError
	{
		add
		{
			Events.AddHandler(EventError, value);
		}
		remove
		{
			Events.RemoveHandler(EventError, value);
		}
	}

	public event ExportProgressUpdatedCallBackHandler PrimeExportProgressUpdated
	{
		add
		{
			Events.AddHandler(EventProgressUpdated, value);
		}
		remove
		{
			Events.RemoveHandler(EventProgressUpdated, value);
		}
	}

	private DeploymentWrapper()
	{
	}

	internal DeploymentWrapper(SPSite site)
	{
		this.site = site;
	}

	internal DeploymentWrapper(SPSite site, SPList list)
	{
		this.site = site;
		this.list = list;
	}

	internal void Copy(string[] sourceSmtObjectIds, string destSmtObjectId)
	{
		ULS.SendTraceTag(947467119u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.Copy() Export-Import begins.");
		SPExport sPExport = null;
		try
		{
			copyDestSmtObject = ObjectSerializer.GetObjectSerializer(site, destSmtObjectId);
			SPExportSettings exportSettings = new SPExportSettings();
			configureExportCopyOrMove(sourceSmtObjectIds, ref exportSettings, SPIncludeVersions.LastMajorAndMinor);
			sPExport = new SPExport(exportSettings);
			sPExport.ProgressUpdated += export_ProgressUpdated;
			sPExport.Run();
			SPImportSettings importSettings = new SPImportSettings();
			configureImportCopyOrMove(exportSettings, ref importSettings);
			SPImport sPImport = new SPImport(importSettings);
			copyOrMoveRequiresVariationsCleanup = true;
			sPImport.Started += importStarted_CopyOrMove;
			sPImport.ObjectImported += import_ObjectImported;
			sPImport.Run();
		}
		catch (UnauthorizedAccessException ex)
		{
			ULS.SendTraceTag(896492398u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, ex.Message);
			throw new SPException(ex.Message, ex);
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(896492399u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, ex2.Message);
			throw new SPException(ex2.Message, ex2);
		}
		finally
		{
			sPExport?.CleanUpAutoGeneratedDataFiles();
			ULS.SendTraceTag(947467120u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "End of DeploymentWrapper.Copy() Export-Import ends.");
		}
	}

	internal void MoveItems(string[] sourceSmtObjectIds, string destSmtObjectId)
	{
		ULS.SendTraceTag(947467121u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.MoveItems() Export-Import begins.");
		SPExport sPExport = null;
		try
		{
			copyDestSmtObject = ObjectSerializer.GetObjectSerializer(site, destSmtObjectId);
			SPExportSettings exportSettings = new SPExportSettings();
			configureExportCopyOrMove(sourceSmtObjectIds, ref exportSettings, SPIncludeVersions.All);
			sPExport = new SPExport(exportSettings);
			sPExport.ProgressUpdated += export_ProgressUpdated;
			sPExport.Run();
			SPImportSettings importSettings = new SPImportSettings();
			configureImportCopyOrMove(exportSettings, ref importSettings);
			SPImport sPImport = new SPImport(importSettings);
			copyOrMoveRequiresVariationsCleanup = CheckIsMoveItemsOutOfSomeVariationHierarchy(sourceSmtObjectIds, destSmtObjectId);
			persistDocId = true;
			sPImport.ObjectImported += import_ObjectImported;
			sPImport.Started += importStarted_CopyOrMove;
			sPImport.Error += import_Error;
			sPImport.Run();
		}
		catch (UnauthorizedAccessException ex)
		{
			ULS.SendTraceTag(947467122u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.MoveItems encountered error '{0}'", ex.Message);
			throw new SPException(ex.Message, ex);
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(947467123u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.MoveItems encountered error '{0}'", ex2.Message);
			throw new SPException(ex2.Message, ex2);
		}
		finally
		{
			sPExport?.CleanUpAutoGeneratedDataFiles();
			ULS.SendTraceTag(947467124u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.MoveItems Export-Import ends.");
		}
	}

	internal PublishingPage CreateVariantPage(PublishingPage sourcePage, PublishingWeb targetAreaParameter, string destPageWebRelativeUrl, string pageLayoutName, string title, string description, bool enforceMajorVersion, out SPWeb webToClose, PageLayout[] targetAreaAvailablePageLayouts)
	{
		ULS.SendTraceTag(879847032u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Begin DeploymentWrapper::CreateVariantPage(), sourcePage = '{0}', targetWeb = '{1}' .", sourcePage.Url, targetAreaParameter.Url);
		webToClose = null;
		SPExport sPExport = null;
		try
		{
			string pageUIVersion = sourcePage.PageUIVersion;
			SPExportSettings exportSettings = new SPExportSettings();
			configureExportVariation(sourcePage, enforceMajorVersion, ref exportSettings);
			sPExport = new SPExport(exportSettings);
			VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantPage_BeforeExport", new InvalidOperationException());
			sPExport.Run();
			VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantPage_AfterExport", new SPException());
			SPImportSettings importSettings = new SPImportSettings();
			configureImportVariation(exportSettings, isCreatePage: true, ref importSettings);
			string text = CommonUtilities.ConcatUrls(targetAreaParameter.Web.ServerRelativeUrl, destPageWebRelativeUrl);
			SPUtility.CreateParentFoldersForFile(targetAreaParameter.PagesList, text, createAsListItem: false);
			importDestPageTargetParentUrl = CommonUtilities.EnsureEndsWithPathSeparator(getParentFolderUrl(text));
			importDestWebServerRelativeUrl = targetAreaParameter.Web.ServerRelativeUrl;
			importSourcePageUrl = sourcePage.Url;
			importSourcePageLayoutUrl = sourcePage.PageLayoutFileUrl;
			importDestPageUrl = destPageWebRelativeUrl;
			importDestPageName = (string.IsNullOrEmpty(title) ? string.Empty : title);
			using (SPImport sPImport = new SPImport(importSettings))
			{
				sPImport.Started += importStarted_CreateVariantPage;
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantPage_BeforeImport", new InvalidOperationException());
				sPImport.Run();
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantPage_AfterImport", new SPException());
			}
			string text2 = CommonUtilities.ConcatUrls(targetAreaParameter.Web.Url, destPageWebRelativeUrl);
			PublishingPage publishingPage = PublishingPage.GetPublishingPageFromVariationContext(text2, out webToClose);
			if (publishingPage != null && publishingPage.ListItem != null)
			{
				if (pageLayoutName != null)
				{
					if (targetAreaAvailablePageLayouts == null)
					{
						targetAreaAvailablePageLayouts = publishingPage.PublishingWeb.GetAvailablePageLayouts();
					}
					PageLayout[] array = targetAreaAvailablePageLayouts;
					foreach (PageLayout pageLayout in array)
					{
						if (string.Compare(pageLayout.Name, pageLayoutName, StringComparison.OrdinalIgnoreCase) == 0)
						{
							VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantPage_BeforeLayoutUpdate", new SPException());
							publishingPage.Layout = pageLayout;
							break;
						}
					}
				}
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantPage_BeforeTitleUpdate", new MissingMethodException());
				if (!string.IsNullOrEmpty(title))
				{
					publishingPage.Title = title;
				}
				if (!string.IsNullOrEmpty(description))
				{
					publishingPage.Description = description;
				}
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantPage_BeforePrevSpawnPageVerUpdate", new SPException());
				publishingPage.PreviousSpawnSourcePageVersion = string.Empty;
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantPage_BeforeCurSrcPageVerUpdate", new SPException());
				publishingPage.CurrentSourcePageVersion = pageUIVersion;
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantPage_BeforeReconciledPageVerUpdate", new SPException());
				publishingPage.ReconciledSourcePageVersion = pageUIVersion;
				publishingPage.RequiresRouting = false;
				VariationsTranslationFacade.ResetTranslationState(publishingPage.ListItem);
				try
				{
					Guid groupId = sourcePage.EnsureRelationship();
					VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantPage_BeforeRelListUpdate", new MissingMethodException());
					publishingPage.RegisterRelationship(groupId, pageUIVersion);
					VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantPage_AfterRelListUpdate", new SPException());
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(129180u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Target page URl = '{0}', Exception = {1}", text2, ex.ToString());
					if (CommonUtilities.IsFatalException(ex))
					{
						throw;
					}
					VariationCreateUpdateError error = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSpawnFailedCreateRelationship, targetAreaParameter.Web.Site.CompatibilityLevel, text2, targetAreaParameter.Uri.ToString());
					throw new VariationsOperationException(error);
				}
				if (publishingPage.FixWebPartUrlsForVariation())
				{
					publishingPage = new PublishingPage(CommonUtilities.TryGetItemFromUrl(targetAreaParameter.Web, text2, null));
				}
				FixupIncomingLinks(sourcePage.ListItem, publishingPage.ListItem);
				publishingPage.FixUpLinksForVariation(sourcePage.Label.TopWebUrl, targetAreaParameter, sourcePage.PublishingWeb);
				publishingPage.FixUpFurlLinksForVariation(targetAreaParameter, sourcePage.PublishingWeb);
				return publishingPage;
			}
			ULS.SendTraceTag(860445u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "can't find page or item at URL {0} to create a variation of", text2);
			VariationCreateUpdateError error2 = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSpawnUnknownException, targetAreaParameter.Web.Site.CompatibilityLevel, sourcePage.Url, targetAreaParameter.Uri.ToString());
			throw new VariationsOperationException(error2);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1684945258u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper::CreateVariantPage() on sourcePage = '{0}', targetWeb = '{1}' catches an unexpected exception: {2}.", sourcePage.Url, targetAreaParameter.Url, ex2.ToString());
			if (CommonUtilities.IsFatalException(ex2) || ex2 is VariationsOperationException)
			{
				throw;
			}
			VariationCreateUpdateError error3 = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSpawnUnknownException, targetAreaParameter.Web.Site.CompatibilityLevel, sourcePage.Url, targetAreaParameter.Uri.ToString());
			throw new VariationsOperationException(error3);
		}
		finally
		{
			if (sPExport != null)
			{
				sPExport.CleanUpAutoGeneratedDataFiles();
				sPExport.Dispose();
			}
			ULS.SendTraceTag(879847221u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "End DeploymentWrapper::CreateVariantPage(), sourcePage = '{0}', targetWeb = '{1}' .", sourcePage.Url, targetAreaParameter.Url);
		}
	}

	internal StringCollection CreateVariantItems(PublishingWeb parentArea, PublishingWeb targetAreaArgument, SPList sourceList, SPList targetListArgument, SPListItemCollection sourceItemBatch, bool enforceMajorVersion, CachedVariationSettings variationSettings, VariationLabel targetLabel, Hashtable pageLayoutTable, Dictionary<string, PageLayout> availableLayoutDict, IVariationsLog lroLogger, List<VariationCreateUpdateError> errors)
	{
		if (list == null)
		{
			return null;
		}
		SPExport sPExport = null;
		ULS.SendTraceTag(2184088u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Begin DeploymentWrapper::CreateVariantItems() on sourceList = '{0}', targetWeb = '{1}'", list.Title, targetAreaArgument.Url);
		try
		{
			targetArea = targetAreaArgument;
			targetList = targetListArgument;
			UpdateWebParts = variationSettings.UpdateWebParts;
			SPExportSettings exportSettings = new SPExportSettings();
			int num = 0;
			MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("CreateHierarchiesListCreation_ConfigureExport");
			using (monitoredScopeWrapper.CreateScope())
			{
				num = configureExportCreateHierarchies(sourceItemBatch, parentArea, enforceMajorVersion, ref exportSettings, errors);
			}
			if (num <= 0)
			{
				ULS.SendTraceTag(74654u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.High, "There were no objects in the list {0} in site {1} valid for variation to {2}. List will be marked as complete", sourceList.Title, parentArea.Url, targetAreaArgument.Url);
				return null;
			}
			sPExport = new SPExport(exportSettings);
			monitoredScopeWrapper = new MonitoredScopeWrapper("CreateHierarchiesListCreation_Export");
			using (monitoredScopeWrapper.CreateScope())
			{
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_BeforeExport", new InvalidOperationException());
				sPExport.Run();
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_AfterExport", new SPException());
				lroLogger.AddSuccess(Resources.GetFormattedString("VariationSuccessfulExportofBatch", num, sourceList.RootFolder.ServerRelativeUrl));
			}
			ULS.SendTraceTag(74655u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Exported {0} items from list: {1}, site: {2}", num.ToString(NumberFormatInfo.InvariantInfo), list.Title, parentArea.Url);
			SPImportSettings importSettings = new SPImportSettings();
			configureImportVariation(exportSettings, isCreatePage: true, ref importSettings);
			using (SPImport sPImport = new SPImport(importSettings))
			{
				importDestWebServerRelativeUrl = targetArea.Web.ServerRelativeUrl;
				sPImport.Started += importStarted_CreateHierarchies;
				monitoredScopeWrapper = new MonitoredScopeWrapper("CreateHierarchiesListCreation_Import");
				using (monitoredScopeWrapper.CreateScope())
				{
					VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_BeforeImport", new SPException());
					sPImport.Run();
					VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_AfterImport", new SPException());
					lroLogger.AddSuccess(Resources.GetFormattedString("VariationSuccessfulImportofBatch", num, targetArea.Label.DisplayName, sourceList.RootFolder.ServerRelativeUrl));
				}
			}
			ULS.SendTraceTag(129179u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Imported {0} items to label {1} from list: '{2}'", num.ToString(NumberFormatInfo.InvariantInfo), targetArea.Label.DisplayName, list.RootFolder.ServerRelativeUrl);
			ULS.SendTraceTag(74657u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Done importing {0} items. Performing post-import fix up for pages in target site {1}", sourceItemBatch.Count.ToString(NumberFormatInfo.InvariantInfo), targetArea.Url);
			StringCollection stringCollection = new StringCollection();
			Dictionary<string, NavigationTermSet> cachedNavigationTermSets = parentArea.GetCachedNavigationTermSets(includeInheritedSettings: true, updateTaxonomyCache: true);
			Dictionary<string, NavigationTermSet> dictionary = ((cachedNavigationTermSets != null && cachedNavigationTermSets.Count != 0) ? targetArea.GetCachedNavigationTermSets(includeInheritedSettings: true) : null);
			VariationsPropagationHelpers.RemoveCommonTermSets(cachedNavigationTermSets, dictionary);
			if (cachedNavigationTermSets != null && cachedNavigationTermSets.Count == 0)
			{
				dictionary = null;
			}
			Dictionary<Guid, NavigationTermSetLookup> dictionary2 = new Dictionary<Guid, NavigationTermSetLookup>();
			Dictionary<PublishingPage, PublishingPage> dictionary3 = new Dictionary<PublishingPage, PublishingPage>();
			for (int i = 0; i < sourceItemBatch.Count; i = checked(i + 1))
			{
				SPListItem sPListItem = sourceItemBatch[i];
				PublishingPage publishingPage = new PublishingPage(sPListItem);
				string pageUIVersion = publishingPage.PageUIVersion;
				if (!targetPageUrlMap.ContainsKey(sPListItem.Url))
				{
					ULS.SendTraceTag(2184089u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "The source page {0} does not need to be exported to the target.", sPListItem.Url);
					continue;
				}
				string text = (string)targetPageUrlMap[sPListItem.Url];
				if (string.IsNullOrEmpty(text))
				{
					ULS.SendTraceTag(74658u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "There was no variant url found for the page {0} in site {1} for target site {2}", sPListItem.Url, parentArea.Url, targetArea.Url);
					continue;
				}
				string text2 = CommonUtilities.ConcatUrls(targetArea.Web.ServerRelativeUrl, text);
				SPListItem sPListItem2 = CommonUtilities.TryGetItemFromUrl(targetArea.Web, text2, MultiLingualResourceList.VariationViewFields);
				if (sPListItem2 == null)
				{
					ULS.SendTraceTag(860446u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "failed to retrieve the target item for {0}", text2);
					VariationCreateUpdateError item = new VariationCreateUpdateError(VariationCreateUpdateError.Type.ItemSpawnUnknownException, variationSettings.SiteCompatibilityLevel, publishingPage.Url, targetLabel.Title);
					errors.Add(item);
					continue;
				}
				FixupIncomingLinks(sPListItem, sPListItem2);
				bool flag = VariationsTranslationFacade.ResetTranslationState(sPListItem2);
				if (list.ID != parentArea.PagesListId)
				{
					if (flag)
					{
						sPListItem2.SystemUpdate();
					}
					ULS.SendTraceTag(2184090u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "The list {0} is not part of the page library so page specific link fixes are skipped for source item {1}.", list.Title, sPListItem.Url);
					continue;
				}
				sPListItem2 = CommonUtilities.TryGetItemFromUrl(targetArea.Web, text2, MultiLingualResourceList.VariationViewFields);
				PublishingPage publishingPage2 = new PublishingPage(sPListItem2);
				string bestMatchPageLayoutForVariation = publishingPage.GetBestMatchPageLayoutForVariation(pageLayoutTable, targetLabel);
				string key = bestMatchPageLayoutForVariation.ToUpperInvariant();
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_BeforeSettingTargetPageLayout", new SPException());
				if (!string.IsNullOrEmpty(bestMatchPageLayoutForVariation) && availableLayoutDict != null && availableLayoutDict.ContainsKey(key))
				{
					publishingPage2.Layout = availableLayoutDict[key];
				}
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_BeforeSettingTargetPagePrevSpawnVer", new SPException());
				publishingPage2.PreviousSpawnSourcePageVersion = string.Empty;
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_BeforeSettingTargetPageSrcVer", new SPException());
				publishingPage2.CurrentSourcePageVersion = pageUIVersion;
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_BeforeSettingTargetPageReconciledVer", new SPException());
				publishingPage2.ReconciledSourcePageVersion = pageUIVersion;
				publishingPage2.RequiresRouting = false;
				try
				{
					Guid groupId = publishingPage.EnsureRelationship();
					VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_BeforeRegisterRelationship", new MissingMethodException());
					publishingPage2.RegisterRelationship(groupId, pageUIVersion);
					VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_AfterRegisterRelationship", new SPException());
					stringCollection.Add(text2);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(860447u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Target page URl = '{0}', Exception = {1}", text2, ex.ToString());
					if (CommonUtilities.IsFatalException(ex))
					{
						throw;
					}
					VariationCreateUpdateError item2 = new VariationCreateUpdateError(VariationCreateUpdateError.Type.ItemSpawnFailedCreateRelationship, variationSettings.SiteCompatibilityLevel, text2);
					errors.Add(item2);
					return null;
				}
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_BeforeWebPartFixup", new SPException());
				if (publishingPage2.FixWebPartUrlsForVariation())
				{
					sPListItem2 = CommonUtilities.TryGetItemFromUrl(targetArea.Web, text2, MultiLingualResourceList.VariationViewFields);
					publishingPage2 = new PublishingPage(sPListItem2);
				}
				VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_CreateVariantItems_BeforeLinkFixup", new SPException());
				publishingPage2.FixUpLinksForVariation(publishingPage.Label.TopWebUrl, targetArea, parentArea);
				ULS.SendTraceTag(129182u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "Link fixup for page '{0}' completed.", publishingPage2.ListItem.Url);
				publishingPage2.PropagateNewNavigationTermsFromPage(publishingPage, cachedNavigationTermSets, dictionary, dictionary2, errors);
				if (dictionary != null)
				{
					dictionary3.Add(publishingPage2, publishingPage);
				}
			}
			if (dictionary3.Count != 0)
			{
				cachedNavigationTermSets = parentArea.GetCachedNavigationTermSets(includeInheritedSettings: true);
				dictionary = null;
				IDisposable disposable = null;
				try
				{
					if (cachedNavigationTermSets != null && cachedNavigationTermSets.Count != 0)
					{
						TaxonomySession taxonomySession = TaxonomyNavigation.CreateTaxonomySessionForEdit(targetArea.Web);
						disposable = TaxonomyNavigation.BeginElevationIfAuthorized(taxonomySession);
						dictionary = targetArea.GetEditableNavigationTermSets(includeInheritedSettings: true, taxonomySession);
					}
					VariationsPropagationHelpers.RemoveCommonTermSets(cachedNavigationTermSets, dictionary);
					if (cachedNavigationTermSets != null && cachedNavigationTermSets.Count == 0)
					{
						dictionary = null;
					}
					dictionary2.Clear();
					foreach (KeyValuePair<PublishingPage, PublishingPage> item4 in dictionary3)
					{
						item4.Key.FixupNavigationPropertiesForVariation(item4.Value, cachedNavigationTermSets, dictionary, dictionary2, errors);
					}
				}
				finally
				{
					disposable?.Dispose();
				}
			}
			return stringCollection;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(74691u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper::CreateVariantItems() on sourceList = '{0}', targetWeb = '{1}' catches an unexpected exception: {2}.", list.Title, targetArea.Url, ex2.ToString());
			if (CommonUtilities.IsFatalException(ex2))
			{
				throw;
			}
			VariationCreateUpdateError item3 = new VariationCreateUpdateError(VariationCreateUpdateError.Type.ItemSpawnUnknownException, variationSettings.SiteCompatibilityLevel, sourceList.RootFolder.ServerRelativeUrl, targetLabel.Title);
			errors.Add(item3);
			return null;
		}
		finally
		{
			if (sPExport != null)
			{
				sPExport.CleanUpAutoGeneratedDataFiles();
				sPExport.Dispose();
			}
			ULS.SendTraceTag(74692u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "End DeploymentWrapper::CreateVariantItems() on sourceList = '{0}', targetWeb = '{1}'", list.Title, targetArea.Url);
		}
	}

	private static string getParentFolderUrl(string pageUrl)
	{
		int length = pageUrl.LastIndexOf("/", StringComparison.Ordinal);
		return pageUrl.Substring(0, length);
	}

	internal void PropagateVariationSourcePage(PublishingPage variationSourcePage, PropagatePagesPayLoadItem pageWorkItem, IVariationsLog lroLogger, List<VariationCreateUpdateError> errors)
	{
		ULS.SendTraceTag(913322038u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Begin DeploymentWrapper::PropagateVariationSourcePage(), variationSourcePage = {0}", variationSourcePage.Url);
		SPSite rootSite = VariationContext.RootSite;
		CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(rootSite);
		StringCollection stringCollection = variationSourcePage.NotifyOrCreateVariations(cachedVariationSettings, pageWorkItem, lroLogger, errors);
		if (stringCollection != null && stringCollection.Count > 0)
		{
			SynchronizePeerPages(variationSourcePage, stringCollection, cachedVariationSettings, lroLogger, errors, retainSourceDefaultPageLayout: false);
		}
		ULS.SendTraceTag(913322039u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "End DeploymentWrapper::PropagateVariationSourcePage(), variationSourcePage = {0}", variationSourcePage.Url);
	}

	private bool CheckIsMoveItemsOutOfSomeVariationHierarchy(string[] sourceSmtObjectIds, string destSmtObjectId)
	{
		bool retValue = true;
		string fromWebUrl = null;
		ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(sourceSmtObjectIds[0]);
		if ("SPFile" == objectSerializer.Type)
		{
			fromWebUrl = objectSerializer.File.ParentFolder.ParentWeb.Url;
		}
		else if ("SPListItem" == objectSerializer.Type)
		{
			fromWebUrl = objectSerializer.ListItem.ParentList.ParentWeb.Url;
		}
		Guid destWebId = Guid.Empty;
		ObjectSerializer objectSerializer2 = ObjectSerializer.GetObjectSerializer(destSmtObjectId);
		if (objectSerializer2.Web != null)
		{
			destWebId = objectSerializer2.Web.ID;
		}
		if (!string.IsNullOrEmpty(fromWebUrl) && destWebId != Guid.Empty)
		{
			string siteUrl = site.Url;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(siteUrl, elevatedSite: true);
				VariationsPublishingOperationValidator variationsPublishingOperationValidator = new VariationsPublishingOperationValidator(variationSettings, fromWebUrl, destWebId);
				variationsPublishingOperationValidator.Examine();
				retValue = variationsPublishingOperationValidator.IsOutOfSomeVariationHierarchy;
			});
		}
		return retValue;
	}

	private void cachePageInfoForXmlFiltering(PublishingPage publishingPage)
	{
		if (publishingPage != null && publishingPage.Layout != null)
		{
			importSourcePageUrls.Add(publishingPage.Url);
			string pageLayoutFileUrl = publishingPage.PageLayoutFileUrl;
			if (!importSourcePageLayoutUrls.Contains(pageLayoutFileUrl))
			{
				importSourcePageLayoutUrls.Add(pageLayoutFileUrl);
			}
		}
	}

	internal void importStarted_SynchronizeItem(object sender, SPDeploymentEventArgs args)
	{
		StringCollection manifestFilePaths = GetManifestFilePaths(args.TempDirectoryPath);
		if (manifestFilePaths == null || manifestFilePaths.Count <= 0)
		{
			ULS.SendTraceTag(1406729u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.importStarted_SynchronizeItem() failed, There are no manifest files");
			throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
		}
		StringEnumerator enumerator = manifestFilePaths.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(current))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
					ModifyXmlForSynchronizeItem(xmlDocument, targetList.GetItemByUniqueId(new Guid(importDestUniqueId)));
				}
				xmlDocument.Save(current);
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		if (args.RootObjects != null)
		{
			ReparentForVariationImport(args.RootObjects);
		}
	}

	internal void SynchronizePeerItems(SPListItem sourceItem, SPList trgtList, CachedVariationSettings varSettings, IVariationsLog lroLogger, List<VariationCreateUpdateError> errors)
	{
		ULS.SendTraceTag(1406725u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Begin DeploymentWrapper::SynchronizePeerItems(), sourceItem = {0}", sourceItem.Name);
		string text = null;
		SPExport sPExport = null;
		SPImport sPImport = null;
		try
		{
			SPExportSettings exportSettings = new SPExportSettings();
			ConfigureExportVariation(sourceItem, enforceMajorVersion: false, ref exportSettings);
			targetList = trgtList;
			importSourcePageUrl = sourceItem.Url;
			Guid peerItemId = MultiLingualResourceList.GetPeerItemId(sourceItem, trgtList);
			importDestUniqueId = peerItemId.ToString();
			SPListItem itemByUniqueId = trgtList.GetItemByUniqueId(peerItemId);
			text = CommonUtilities.ConcatUrls(trgtList.ParentWeb.ServerRelativeUrl, itemByUniqueId.Url);
			if (itemByUniqueId == null)
			{
				ULS.SendTraceTag(1406726u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper::SynchronizePeerItems() failed to synchronize because the target item '{0}' could not be found.", text);
				VariationCreateUpdateError item = new VariationCreateUpdateError(VariationCreateUpdateError.Type.ItemSyncFailedGetTargetItem, varSettings.SiteCompatibilityLevel, text, sourceItem.Url);
				errors.Add(item);
				return;
			}
			VariationsTargetFieldHandler variationsTargetFieldHandler = new VariationsTargetFieldHandler();
			variationsTargetFieldHandler.KeepFromItem(itemByUniqueId);
			sPExport = new SPExport(exportSettings);
			sPExport.Run();
			SPImportSettings importSettings = new SPImportSettings();
			configureImportVariation(exportSettings, isCreatePage: false, ref importSettings);
			importSettings.RetainObjectIdentity = true;
			sPImport = new SPImport(importSettings);
			importDestPageTargetParentUrl = CommonUtilities.EnsureEndsWithPathSeparator(getParentFolderUrl(text));
			importDestWebServerRelativeUrl = trgtList.ParentWeb.ServerRelativeUrl;
			importDestPageUrl = itemByUniqueId.Url;
			importDestPageName = itemByUniqueId.Title;
			sPImport.Started += importStarted_SynchronizeItem;
			sPImport.Run();
			itemByUniqueId = trgtList.GetItemByUniqueId(peerItemId);
			if (itemByUniqueId != null)
			{
				variationsTargetFieldHandler.ApplyToItem(itemByUniqueId);
				FixupIncomingLinks(sourceItem, itemByUniqueId);
				VariationsTranslationFacade.ResetTranslationState(itemByUniqueId);
				itemByUniqueId.SystemUpdate();
			}
			lroLogger.AddSuccess(Resources.GetFormattedString("VariationSuccessfulItemUpdateText", text, sourceItem.Url));
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1406727u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Failure DeploymentWrapper::SynchronizePeerItems(), sourceItem = {0}, exception: {1}", sourceItem.Name, ex.Message);
			errors.Add(new VariationCreateUpdateError(VariationCreateUpdateError.Type.ItemSyncUnknownException, varSettings.SiteCompatibilityLevel, text));
		}
		finally
		{
			sPImport?.Dispose();
			sPExport?.Dispose();
			ULS.SendTraceTag(1406728u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "End DeploymentWrapper::SynchronizePeerItems(), sourceItem = {0}", sourceItem.Name);
		}
	}

	private static void SafeModifyAttribute(XmlNode node, string attributeName, string newValue)
	{
		if (node.Attributes[attributeName] != null)
		{
			node.Attributes[attributeName].Value = newValue;
			return;
		}
		ULS.SendTraceTag(1876834u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "SafeModifyAttribute: can't find expexted attribute {0} in node {1}", newValue, node.OuterXml);
	}

	private void ModifyItemObjectNodeForSynchronizeItem(XmlNode objectNode, SPWeb targetWeb, SPListItem targetItem)
	{
		SafeModifyAttribute(objectNode, "ParentId", targetList.ID.ToString());
		SafeModifyAttribute(objectNode, "Url", CommonUtilities.ConcatUrls(targetWeb.ServerRelativeUrl, targetItem.Url));
		SafeModifyAttribute(objectNode, "ParentWebUrl", targetWeb.ServerRelativeUrl);
		SafeModifyAttribute(objectNode, "ParentWebId", targetWeb.ID.ToString());
	}

	private void ModifyFileObjectNodeForSynchronizeItem(XmlNode objectNode, SPWeb targetWeb, SPListItem targetItem)
	{
		SafeModifyAttribute(objectNode, "Id", targetItem.UniqueId.ToString());
		ModifyItemObjectNodeForSynchronizeItem(objectNode, targetWeb, targetItem);
	}

	private void ModifyListItemNodeForSynchronizeItem(XmlNode listItemNode, SPWeb targetWeb, SPListItem targetItem)
	{
		SafeModifyAttribute(listItemNode, "FileUrl", targetItem.Url);
		SafeModifyAttribute(listItemNode, "ParentFolderId", targetList.RootFolder.UniqueId.ToString());
		SafeModifyAttribute(listItemNode, "ParentWebId", targetWeb.ID.ToString());
		SafeModifyAttribute(listItemNode, "ParentListId", targetList.ID.ToString());
		SafeModifyAttribute(listItemNode, "DirName", CommonUtilities.ConcatUrls(targetWeb.ServerRelativeUrl, targetList.RootFolder.Url));
		SafeModifyAttribute(listItemNode, "DocId", targetItem.UniqueId.ToString());
	}

	private void ModifyFileNodeForSynchronizeItem(XmlNode fileNode, SPWeb targetWeb, SPListItem targetItem)
	{
		SafeModifyAttribute(fileNode, "Id", targetItem.UniqueId.ToString());
		SafeModifyAttribute(fileNode, "Url", targetItem.Url);
		SafeModifyAttribute(fileNode, "ParentWebId", targetWeb.ID.ToString());
		SafeModifyAttribute(fileNode, "ParentWebUrl", targetWeb.ServerRelativeUrl);
		SafeModifyAttribute(fileNode, "ListId", targetList.ID.ToString());
		SafeModifyAttribute(fileNode, "ParentId", targetList.RootFolder.UniqueId.ToString());
	}

	private void ModifyXmlForSynchronizeItem(XmlDocument manifestDom, SPListItem targetItem)
	{
		SPWeb web = targetItem.Web;
		XmlNamespaceManager namespaceManager = GetNamespaceManager(manifestDom);
		ModifyManifestFilterObjectsOutsideWeb(manifestDom, namespaceManager, importSourceLabelServerRelativeUrl);
		XmlNode listItemNode = GetListItemNode(importSourcePageUrl, manifestDom, namespaceManager);
		ModifyListItemNodeForSynchronizeItem(listItemNode, web, targetItem);
		ModifyManifestVersions(listItemNode, namespaceManager, "./deployment:Versions/deployment:ListItem[@Version=\"{0}\"]");
		XmlNode parentNode = listItemNode.ParentNode;
		ModifyItemObjectNodeForSynchronizeItem(parentNode, web, targetItem);
		XmlNode fileNode = GetFileNode(importSourcePageUrl, manifestDom, namespaceManager);
		if (fileNode != null)
		{
			ModifyFileNodeForSynchronizeItem(fileNode, web, targetItem);
			parentNode = fileNode.ParentNode;
			ModifyFileObjectNodeForSynchronizeItem(parentNode, web, targetItem);
			ModifyManifestVersions(fileNode, namespaceManager, "./deployment:Versions/deployment:File[@Version=\"{0}\"]");
		}
	}

	internal void SynchronizePeerPages(PublishingPage sourcePage, StringCollection urlsOfPagesToUpdate, CachedVariationSettings varSettings, IVariationsLog lroLogger, List<VariationCreateUpdateError> errors, bool retainSourceDefaultPageLayout)
	{
		ULS.SendTraceTag(913322041u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Begin DeploymentWrapper::SynchronizePeerPages(), sourcePage = {0}", sourcePage.Url);
		string text = sourcePage.Uri.ToString();
		VariationCreateUpdateError variationCreateUpdateError = null;
		try
		{
			SPExportSettings exportSettings = new SPExportSettings();
			configureExportVariation(sourcePage, enforceMajorVersion: false, ref exportSettings);
			importSourcePageUrl = sourcePage.Url;
			importSourcePageLayoutUrl = sourcePage.PageLayoutFileUrl;
			SPWeb rootWeb = VariationContext.RootWeb;
			SPList relationshipList = RelationshipListUtility.GetRelationshipList(rootWeb);
			string variationGroupId = sourcePage.VariationGroupId;
			string pageUIVersion = sourcePage.PageUIVersion;
			SPListItem sPListItem = null;
			StringEnumerator enumerator = urlsOfPagesToUpdate.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					ULS.SendTraceTag(913322081u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper::SynchronizePeerPages(), Begin to sync the targetPage = {0}", current);
					PublishingPage publishingPage = null;
					SPWeb webToClose = null;
					SPExport sPExport = null;
					try
					{
						publishingPage = PublishingPage.GetPublishingPageFromVariationContext(current, out webToClose);
						if (publishingPage == null || webToClose == null)
						{
							ULS.SendTraceTag(129183u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper::SynchronizePeerPages() failed to synchronize because the target page '{0}' could not be found. Relationships list has an entry for this page", current);
							if (varSettings.SiteCompatibilityLevel < 15)
							{
								variationCreateUpdateError = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSyncFailedGetTargetPage);
								variationCreateUpdateError.ErrorMessage = Resources.GetFormattedString("UpdateVariationsLroUpdateError", current, text);
							}
							else
							{
								variationCreateUpdateError = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSyncFailedGetTargetPage, varSettings.SiteCompatibilityLevel, current, text);
							}
							errors.Add(variationCreateUpdateError);
							continue;
						}
						if (publishingPage.IsOnHold)
						{
							ULS.SendTraceTag(1681088823u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper::SynchronizePeerPages() failed to synchronize because the targetPage '{0}' is On Hold.", current);
							if (varSettings.SiteCompatibilityLevel < 15)
							{
								variationCreateUpdateError = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSpawnTargetPageOnHold);
								variationCreateUpdateError.ErrorMessage = Resources.GetFormattedString("UpdateVariationsLroUpdateError", current, text) + " " + Resources.GetString("ErrorUpdateVariationPageTargetPageOnHold");
							}
							else
							{
								variationCreateUpdateError = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSpawnTargetPageOnHold, varSettings.SiteCompatibilityLevel, current, text);
							}
							errors.Add(variationCreateUpdateError);
							continue;
						}
						if (publishingPage.IsRecord)
						{
							ULS.SendTraceTag(1681088824u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper::SynchronizePeerPages() failed to synchronize because the targetPage '{0}' is a Record.", current);
							if (varSettings.SiteCompatibilityLevel < 15)
							{
								variationCreateUpdateError = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSpawnTargetPageIsRecord);
								variationCreateUpdateError.ErrorMessage = Resources.GetFormattedString("UpdateVariationsLroUpdateError", current, text) + " " + Resources.GetString("ErrorUpdateVariationPageTargetPageIsRecord");
							}
							else
							{
								variationCreateUpdateError = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSpawnTargetPageIsRecord, varSettings.SiteCompatibilityLevel, current, text);
							}
							errors.Add(variationCreateUpdateError);
							continue;
						}
						string text2 = CommonUtilities.ConcatUrls(webToClose.ServerRelativeUrl, publishingPage.Url);
						bool forceCheckin = false;
						bool flag = ForceCheckinBeforeSync(sourcePage, publishingPage, current, varSettings, ref forceCheckin, errors);
						BehaviorPointData behaviorPointData = VariationSettings.bihConsumer.BehaveAndGetData("DeploymentWrapper_SynchronizePeerPages_ForceCheckInFailed");
						if (behaviorPointData != null && behaviorPointData.BooleanData.HasValue)
						{
							flag = behaviorPointData.BooleanData.Value;
						}
						if (!flag)
						{
							ULS.SendTraceTag(1651914040u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper::SynchronizePeerPages() failed to synchronize because the targetPage '{0}' is checked out and failed to checked in.", current);
							continue;
						}
						if (forceCheckin)
						{
							sPListItem = CommonUtilities.TryGetItemFromUrl(webToClose, text2, null);
							publishingPage = new PublishingPage(sPListItem);
						}
						string title = null;
						string description = null;
						if (varSettings.EnablePersistingTitleAndDescription)
						{
							title = publishingPage.Title;
							description = publishingPage.Description;
						}
						DateTime startDate = publishingPage.StartDate;
						DateTime endDate = publishingPage.EndDate;
						PageLayout layout = publishingPage.Layout;
						string audience = publishingPage.Audience;
						SPUser contact = publishingPage.Contact;
						string localContactName = publishingPage.LocalContactName;
						string localContactEmail = publishingPage.LocalContactEmail;
						string localContactImage = publishingPage.LocalContactImage;
						string propagatedNavigationTerms = publishingPage.PropagatedNavigationTerms;
						string previousSpawnSourcePageVersion = publishingPage.PreviousSpawnSourcePageVersion;
						VariationsTargetFieldHandler variationsTargetFieldHandler = new VariationsTargetFieldHandler();
						variationsTargetFieldHandler.KeepFromItem(publishingPage.ListItem);
						VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_SynchronizePeerPages_BeforeExport", new MissingMethodException());
						sPExport = new SPExport(exportSettings);
						sPExport.Run();
						VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_SynchronizePeerPages_BeforeExport", new SPException());
						SPImportSettings importSettings = new SPImportSettings();
						configureImportVariation(exportSettings, isCreatePage: false, ref importSettings);
						PublishingWeb publishingWeb = publishingPage.PublishingWeb;
						using (SPImport sPImport = new SPImport(importSettings))
						{
							importDestPageTargetParentUrl = CommonUtilities.EnsureEndsWithPathSeparator(getParentFolderUrl(text2));
							importDestWebServerRelativeUrl = publishingWeb.Web.ServerRelativeUrl;
							importDestPageUrl = publishingPage.Url;
							importDestPageName = publishingPage.Title;
							sPImport.Started += importStarted_SynchronizePage;
							VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_SynchronizePeerPages_BeforeImport", new SPException());
							sPImport.Run();
							VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_SynchronizePeerPages_AfterImport", new SPException());
						}
						ULS.SendTraceTag(129184u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "DeploymentWrapper::SynchronizePeerPages(), Completed importing the targetPage = {0}", text2);
						sPListItem = CommonUtilities.TryGetItemFromUrl(webToClose, text2, null);
						publishingPage = new PublishingPage(sPListItem);
						if (publishingPage != null && publishingPage.ListItem != null)
						{
							if (varSettings.EnablePersistingTitleAndDescription)
							{
								publishingPage.Title = title;
								publishingPage.Description = description;
							}
							publishingPage.StartDate = startDate;
							publishingPage.EndDate = endDate;
							if (layout != null)
							{
								publishingPage.Layout = layout;
							}
							publishingPage.Audience = audience;
							publishingPage.Contact = contact;
							publishingPage.LocalContactName = localContactName;
							publishingPage.LocalContactEmail = localContactEmail;
							publishingPage.LocalContactImage = localContactImage;
							publishingPage.PropagatedNavigationTerms = propagatedNavigationTerms;
							publishingPage.PreviousSpawnSourcePageVersion = previousSpawnSourcePageVersion;
							publishingPage.CurrentSourcePageVersion = pageUIVersion;
							publishingPage.ReconciledSourcePageVersion = pageUIVersion;
							variationsTargetFieldHandler.ApplyToItem(publishingPage.ListItem);
							FixupIncomingLinks(sourcePage.ListItem, publishingPage.ListItem);
							VariationsTranslationFacade.ResetTranslationState(publishingPage.ListItem);
							VariationSettings.bihConsumer.BehaveAndThrow("DeploymentWrapper_SynchronizePeerPages_BeforePageUpdate", new SPException());
							if (retainSourceDefaultPageLayout && publishingPage.IsDefaultPage)
							{
								publishingPage.ListItem[FieldId.PageLayout] = sourcePage.ListItem[FieldId.PageLayout];
							}
							publishingPage.ListItem.SystemUpdate();
							string text3 = CommonUtilities.ConcatUrls(importDestWebServerRelativeUrl, publishingPage.Url);
							RelationshipListUtility.SetRelationshipListEntryDeletedStatusAndLastPropagatedSourcePageVersion(relationshipList, variationGroupId, text3, deleted: false, pageUIVersion);
							publishingPage.PropagateNewNavigationTermsFromPage(sourcePage, errors);
							publishingPage.FixupNavigationPropertiesForVariation(sourcePage, errors);
							if (UpdateWebParts && publishingPage.FixWebPartUrlsForVariation())
							{
								sPListItem = CommonUtilities.TryGetItemFromUrl(webToClose, text3, null);
								publishingPage = new PublishingPage(sPListItem);
							}
							publishingPage.FixUpLinksForVariation(sourcePage.Label.TopWebUrl, publishingWeb, sourcePage.PublishingWeb);
							if (lroLogger != null)
							{
								string successMessage = (forceCheckin ? Resources.GetFormattedString("VariationSuccessfulPageUpdateWithCheckinText", current) : Resources.GetFormattedString("VariationSuccessfulPageUpdateText", current));
								lroLogger.AddSuccess(successMessage);
							}
							ULS.SendTraceTag(129185u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "DeploymentWrapper::SynchronizePeerPages(), Completed synchronizing the targetPage = {0}", text2);
							VariationsEmail.SendPageSuccessEmail(varSettings, publishingPage, VariationsEmail.SyncOrCreate.SyncTargetUpdated);
							ULS.SendTraceTag(1431387u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SynchronizePeerPages: Succesfully sent page success email for page '{0}'.", publishingPage.Url);
						}
						else
						{
							ULS.SendTraceTag(947288422u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper::SynchronizePeerPages() failed to synchronize because the target page '{0}' could not be loaded.", current);
							variationCreateUpdateError = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSyncFailedGetTargetPage, varSettings.SiteCompatibilityLevel, current, text);
							errors.Add(variationCreateUpdateError);
							VariationsEmail.SendPageSynchronizationFailureEmail(varSettings, variationCreateUpdateError.ErrorType, sourcePage, publishingPage);
							ULS.SendTraceTag(1431389u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SynchronizePeerPages: Succesfully sent page synchronization failure email for page '{0}'.", publishingPage.Url);
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(926442856u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper::SynchronizePeerPages() catches Exception. Spawn failed for the target page '{0}', exception {1}.", current, ex.ToString());
						if (CommonUtilities.IsFatalException(ex))
						{
							throw;
						}
						if (varSettings.SiteCompatibilityLevel < 15)
						{
							variationCreateUpdateError = new VariationCreateUpdateError(VariationCreateUpdateError.Type.NonVariationsException);
							variationCreateUpdateError.ErrorMessage = Resources.GetFormattedString("UpdateVariationsLroUpdateError", current, text) + ex.Message;
						}
						else
						{
							variationCreateUpdateError = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSpawnUnknownException, varSettings.SiteCompatibilityLevel, text, current);
						}
						errors.Add(variationCreateUpdateError);
						VariationsEmail.SendPageSynchronizationFailureEmail(varSettings, variationCreateUpdateError.ErrorType, sourcePage, publishingPage);
					}
					finally
					{
						if (sPExport != null)
						{
							ULS.SendTraceTag(1431390u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SynchronizePeerPages: Now cleaning up auto generated data files for export.");
							sPExport.CleanUpAutoGeneratedDataFiles();
							sPExport.Dispose();
						}
						webToClose?.Close();
					}
					ULS.SendTraceTag(1651914041u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper::SynchronizePeerPages(), End to sync the targetPage = {0}", current);
				}
			}
			finally
			{
				if (enumerator is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
		}
		finally
		{
			ULS.SendTraceTag(896492593u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "End DeploymentWrapper::SynchronizePeerPages(), sourcePage = {0}", sourcePage.Url);
		}
	}

	private static void PerformReplaceLink(SPWeb itemWeb, string itemUrlToFix, string originalLink, string fixedLink)
	{
		SPListItem listItem = itemWeb.GetListItem(itemUrlToFix);
		listItem.ReplaceLink(originalLink, fixedLink);
	}

	private static void FixupIncomingLinks(SPListItem sourceItem, SPListItem targetItem)
	{
		SPWeb web = sourceItem.Web;
		SPWeb web2 = targetItem.Web;
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web2);
		string serverRelativeUrlFromFullUrl = CommonUtilities.GetServerRelativeUrlFromFullUrl(publishingWeb.Label.TopWebUrl);
		string originalLink = CommonUtilities.ConcatUrls(web.ServerRelativeUrl, sourceItem.Url);
		string fixedLink = CommonUtilities.ConcatUrls(web2.ServerRelativeUrl, targetItem.Url);
		foreach (SPLink backwardLink in sourceItem.BackwardLinks)
		{
			if (!backwardLink.ServerRelativeUrl.StartsWith(serverRelativeUrlFromFullUrl, StringComparison.OrdinalIgnoreCase))
			{
				continue;
			}
			if (backwardLink.WebId != web2.ID)
			{
				using SPWeb itemWeb = web.Site.OpenWeb(backwardLink.WebId);
				PerformReplaceLink(itemWeb, backwardLink.ServerRelativeUrl, originalLink, fixedLink);
			}
			else
			{
				PerformReplaceLink(web2, backwardLink.ServerRelativeUrl, originalLink, fixedLink);
			}
		}
	}

	private static bool ForceCheckinBeforeSync(PublishingPage sourcePage, PublishingPage destPage, string synchronizeDestUrl, CachedVariationSettings varSettings, ref bool forceCheckin, List<VariationCreateUpdateError> errors)
	{
		if (destPage.ListItem.File.CheckOutType != SPFile.SPCheckOutType.None)
		{
			try
			{
				destPage.ListItem.File.CheckIn(Resources.GetString("VariationForceCheckin"), SPCheckinType.MinorCheckIn);
				forceCheckin = true;
				ULS.SendTraceTag(1431391u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ForceCheckinBeforeSync: Succesfully checked-in page '{0}'.", destPage.Url);
			}
			catch (SPException)
			{
				VariationCreateUpdateError variationCreateUpdateError = new VariationCreateUpdateError(VariationCreateUpdateError.Type.PageSyncFailedToCheckinTarget, varSettings.SiteCompatibilityLevel, synchronizeDestUrl, sourcePage.Uri.ToString());
				errors.Add(variationCreateUpdateError);
				VariationsEmail.SendPageSynchronizationFailureEmail(varSettings, variationCreateUpdateError.ErrorType, sourcePage, destPage);
				return false;
			}
		}
		return true;
	}

	private static StringCollection GetManifestFilePaths(string tempDirectoryPath)
	{
		if (string.IsNullOrEmpty(tempDirectoryPath))
		{
			return null;
		}
		StringCollection stringCollection = new StringCollection();
		string url = tempDirectoryPath + "\\SystemData.Xml";
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(url))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlNamespaceManager systemDataNamespaceManager = GetSystemDataNamespaceManager(xmlDocument);
		XmlNode xmlNode = xmlDocument.SelectSingleNode("//systemdata:SystemData/systemdata:ManifestFiles", systemDataNamespaceManager);
		if (xmlNode.HasChildNodes)
		{
			foreach (XmlNode childNode in xmlNode.ChildNodes)
			{
				XmlAttribute xmlAttribute = childNode.Attributes["Name"];
				if (xmlAttribute == null)
				{
					ULS.SendTraceTag(947156070u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.GetManifestFilePaths() failed, no name attribute for Manifest File Node");
					throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
				}
				string value = childNode.Attributes["Name"].Value;
				ULS.SendTraceTag(1431394u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GetManifestFilePaths: found manifest file '{0}'.", value);
				stringCollection.Add(tempDirectoryPath + "\\" + value);
			}
			return stringCollection;
		}
		ULS.SendTraceTag(947156071u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.GetManifestFilePaths() failed, There are no Manifest files in {0}.", tempDirectoryPath);
		throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
	}

	private void importStarted_CopyOrMove(object sender, SPDeploymentEventArgs args)
	{
		StringCollection manifestFilePaths = GetManifestFilePaths(args.TempDirectoryPath);
		if (manifestFilePaths == null || manifestFilePaths.Count <= 0)
		{
			ULS.SendTraceTag(947156072u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.importStarted_CopyOrMove() failed, There are no manifest files");
			throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
		}
		if (args.RootObjects != null)
		{
			ReparentForCopyImport(args.RootObjects);
		}
		StringEnumerator enumerator = manifestFilePaths.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(current))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
				}
				ModifyXmlForCopyOrMove(xmlDocument);
				xmlDocument.Save(current);
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
	}

	private void importStarted_CreateHierarchies(object sender, SPDeploymentEventArgs args)
	{
		StringCollection manifestFilePaths = GetManifestFilePaths(args.TempDirectoryPath);
		if (manifestFilePaths == null || manifestFilePaths.Count <= 0)
		{
			ULS.SendTraceTag(74693u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.importStarted_CreateHierarchies() failed, There are no manifest files");
			throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
		}
		StringEnumerator enumerator = manifestFilePaths.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(current))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
					ModifyXmlForCreateHierarchies(xmlDocument);
				}
				xmlDocument.Save(current);
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		if (args.RootObjects != null)
		{
			ReparentForCreateHierarchies(args.RootObjects);
		}
	}

	private void importStarted_CreateVariantPage(object sender, SPDeploymentEventArgs args)
	{
		StringCollection manifestFilePaths = GetManifestFilePaths(args.TempDirectoryPath);
		if (manifestFilePaths == null || manifestFilePaths.Count <= 0)
		{
			ULS.SendTraceTag(947288423u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.importStarted_CreateVariantPage() failed, There are no manifest files");
			throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
		}
		sourceItemNodeFound = false;
		sourcePageNodeFound = false;
		StringEnumerator enumerator = manifestFilePaths.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(current))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
				}
				ModifyXmlForCreateVariantPage(xmlDocument);
				xmlDocument.Save(current);
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		if (!sourcePageNodeFound)
		{
			ULS.SendTraceTag(947156074u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.GetFileNode() failed, importSourcePageUrl = {0}.", importSourcePageUrl);
			throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
		}
		if (!sourceItemNodeFound)
		{
			ULS.SendTraceTag(926442858u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.GetListItemNode() failed, importSourcePageUrl = {0}.", importSourcePageUrl);
			throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
		}
		if (args.RootObjects != null)
		{
			ReparentForVariationImport(args.RootObjects);
		}
	}

	private void importStarted_SynchronizePage(object sender, SPDeploymentEventArgs args)
	{
		StringCollection manifestFilePaths = GetManifestFilePaths(args.TempDirectoryPath);
		if (manifestFilePaths == null || manifestFilePaths.Count <= 0)
		{
			ULS.SendTraceTag(947288424u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.importStarted_SynchronizePage() failed, There are no manifest files");
			throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
		}
		sourcePageNodeFound = false;
		sourceItemNodeFound = false;
		StringEnumerator enumerator = manifestFilePaths.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(current))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
				}
				ModifyXmlForSynchronizePage(xmlDocument);
				xmlDocument.Save(current);
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		if (!sourcePageNodeFound)
		{
			ULS.SendTraceTag(947156078u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.GetFileNode() failed, importSourcePageUrl = {0}.", importSourcePageUrl);
			throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
		}
		if (!sourceItemNodeFound)
		{
			ULS.SendTraceTag(947156079u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.GetListItemNode() failed, importSourcePageUrl = {0}.", importSourcePageUrl);
			throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
		}
		if (args.RootObjects != null)
		{
			ReparentForVariationImport(args.RootObjects);
		}
	}

	private void ReparentForVariationImport(SPImportObjectCollection rootObjects)
	{
		foreach (SPImportObject rootObject in rootObjects)
		{
			rootObject.TargetParentUrl = importDestPageTargetParentUrl;
		}
	}

	private void ModifyXmlForCopyOrMove(XmlDocument manifestDom)
	{
		XmlNamespaceManager nsmgr = GetNamespaceManager(manifestDom);
		StringEnumerator enumerator = importSourcePageLayoutUrls.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				ModifyManifestPageLayoutFiltering(current, manifestDom, nsmgr);
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		StringEnumerator enumerator2 = importSourcePageDependencies.GetEnumerator();
		try
		{
			while (enumerator2.MoveNext())
			{
				string current2 = enumerator2.Current;
				ModifyDependencyFiltering(current2, manifestDom, nsmgr);
			}
		}
		finally
		{
			if (enumerator2 is IDisposable disposable2)
			{
				disposable2.Dispose();
			}
		}
		StringEnumerator enumerator3 = importSourcePageUrls.GetEnumerator();
		try
		{
			while (enumerator3.MoveNext())
			{
				string current3 = enumerator3.Current;
				XmlNode fileNode = GetFileNode(current3, manifestDom, nsmgr);
				if (fileNode != null)
				{
					ModifyManifestVersions(fileNode, nsmgr, "./deployment:Versions/deployment:File[@Version=\"{0}\"]");
					ModifyManifestFileWebParts(fileNode, nsmgr, isCreatePage: true);
					ModifyManifestFileLinks(fileNode, nsmgr);
				}
				XmlNode listItemNode = GetListItemNode(current3, manifestDom, nsmgr);
				if (listItemNode != null)
				{
					ModifyManifestVersions(listItemNode, nsmgr, "./deployment:Versions/deployment:ListItem[@Version=\"{0}\"]");
				}
			}
		}
		finally
		{
			if (enumerator3 is IDisposable disposable3)
			{
				disposable3.Dispose();
			}
		}
		StringEnumerator enumerator4 = importListItemUrls.GetEnumerator();
		try
		{
			while (enumerator4.MoveNext())
			{
				string current4 = enumerator4.Current;
				XmlNode listItemNode2 = GetListItemNode(current4, manifestDom, nsmgr);
				if (listItemNode2 != null)
				{
					XmlAttribute xmlAttribute = listItemNode2.Attributes["DocId"];
					if (xmlAttribute != null)
					{
						xmlAttribute.Value = Guid.NewGuid().ToString();
					}
				}
			}
		}
		finally
		{
			if (enumerator4 is IDisposable disposable4)
			{
				disposable4.Dispose();
			}
		}
		clearVariationFields = copyOrMoveRequiresVariationsCleanup;
		string[] array = new string[1] { persistDocId ? "_dlc_DocIdPersistId" : "_dlc_DocId" };
		XmlNodeList fileNodes = GetFileNodes(manifestDom, nsmgr);
		if (fileNodes != null)
		{
			foreach (XmlNode item in fileNodes)
			{
				if (copyOrMoveRequiresVariationsCleanup)
				{
					ModifyManifestFileVariationsFiltering(item, item, nsmgr, filterPageLayout: true);
				}
				ModifyManifestPropertiesFiltering(item, nsmgr, array, setValueToEmptyString: true);
			}
		}
		XmlNodeList listItemNodes = GetListItemNodes(manifestDom, nsmgr);
		if (listItemNodes != null)
		{
			foreach (XmlNode item2 in listItemNodes)
			{
				if (copyOrMoveRequiresVariationsCleanup)
				{
					ModifyManifestListItemVariationsFiltering(item2, item2, nsmgr, filterPageLayout: false);
				}
				ModifyManifestListItemFieldsFiltering(item2, nsmgr, array, setValueToEmptyString: true);
			}
		}
		string siteUrl = site.Url;
		XmlNodeList spobjectNodes = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(siteUrl, elevatedSite: true);
			string parentId = variationSettings.GlobalRelationshipList.ID.ToString().ToLowerInvariant();
			spobjectNodes = GetNodesBasedOnParentId(parentId, manifestDom, nsmgr);
		});
		if (spobjectNodes != null)
		{
			XmlNode sPObjectsNode = GetSPObjectsNode(manifestDom, nsmgr);
			foreach (XmlNode item3 in spobjectNodes)
			{
				sPObjectsNode.RemoveChild(item3);
			}
		}
		if (!copyOrMoveRequiresVariationsCleanup)
		{
			return;
		}
		string[] propertiesToFilter = new string[1] { "Variation Group Id" };
		XmlNodeList webNodes = GetWebNodes(manifestDom, nsmgr);
		foreach (XmlNode item4 in webNodes)
		{
			ModifyManifestPropertiesFiltering(item4, nsmgr, propertiesToFilter, setValueToEmptyString: false);
		}
	}

	private void ModifyXmlForCreateVariantPage(XmlDocument manifestDom)
	{
		XmlNamespaceManager namespaceManager = GetNamespaceManager(manifestDom);
		ModifyManifestFilterObjectsOutsideWeb(manifestDom, namespaceManager, importSourceLabelServerRelativeUrl);
		ModifyManifestPageLayoutFiltering(importSourcePageLayoutUrl, manifestDom, namespaceManager);
		XmlNode fileNode = GetFileNode(importSourcePageUrl, manifestDom, namespaceManager);
		if (fileNode != null)
		{
			sourcePageNodeFound = true;
			ModifyManifestFileUrlAndName(fileNode);
			ModifyManifestVersions(fileNode, namespaceManager, "./deployment:Versions/deployment:File[@Version=\"{0}\"]");
			ModifyManifestFileVariationsFiltering(fileNode, fileNode, namespaceManager, filterPageLayout: false);
			string[] propertiesToFilter = new string[8] { "RcaSourceDocId", "RcaContentField", "RcaStylesField", "RcaTransformerId", "IconOverlay", "ecm_ItemIsLocked", "ecm_ItemLockHolders", "ecm_ItemDeleteBlockHolders" };
			ModifyManifestPropertiesFiltering(fileNode, namespaceManager, propertiesToFilter, setValueToEmptyString: true);
			ModifyManifestPropertiesFiltering(fileNode, namespaceManager, ratingsProperties);
			ModifyManifestFileWebParts(fileNode, namespaceManager, isCreatePage: true);
			ModifyManifestFileLinks(fileNode, namespaceManager);
		}
		XmlNode listItemNode = GetListItemNode(importSourcePageUrl, manifestDom, namespaceManager);
		if (listItemNode != null)
		{
			sourceItemNodeFound = true;
			ModifyManifestListItemUrlAndName(listItemNode);
			ModifyManifestVersions(listItemNode, namespaceManager, "./deployment:Versions/deployment:ListItem", specifyVersion: false);
			ModifyManifestListItemVariationsFiltering(listItemNode, listItemNode, namespaceManager, filterPageLayout: false);
			string[] fieldsToFilterOut = new string[5] { "RcaSourceDocId", "IconOverlay", "ecm_ItemIsLocked", "ecm_ItemLockHolders", "ecm_ItemDeleteBlockHolders" };
			ModifyManifestListItemFieldsFiltering(listItemNode, namespaceManager, fieldsToFilterOut, setValueToEmptyString: true);
			ModifyManifestListItemFieldsFiltering(listItemNode, namespaceManager, ratingsProperties);
		}
	}

	private void ModifyXmlForCreateHierarchies(XmlDocument manifestDom)
	{
		XmlNamespaceManager namespaceManager = GetNamespaceManager(manifestDom);
		StringEnumerator enumerator = importSourcePageLayoutUrls.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				ModifyManifestPageLayoutFiltering(current, manifestDom, namespaceManager);
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		string[] array = new string[8] { "RcaSourceDocId", "RcaContentField", "RcaStylesField", "RcaTransformerId", "IconOverlay", "ecm_ItemIsLocked", "ecm_ItemLockHolders", "ecm_ItemDeleteBlockHolders" };
		foreach (string key in targetPageUrlMap.Keys)
		{
			XmlNode fileNode = GetFileNode(key, manifestDom, namespaceManager);
			if (fileNode != null)
			{
				ModifyManifestFileUrlAndName(fileNode, key, (string)targetPageUrlMap[key], string.Empty);
				ModifyManifestVersions(fileNode, namespaceManager, "./deployment:Versions/deployment:File[@Version=\"{0}\"]");
				ModifyManifestFileVariationsFiltering(fileNode, fileNode, namespaceManager, filterPageLayout: false);
				ModifyManifestPropertiesFiltering(fileNode, namespaceManager, array, setValueToEmptyString: true);
				ModifyManifestPropertiesFiltering(fileNode, namespaceManager, ratingsProperties);
				ModifyManifestFileWebParts(fileNode, namespaceManager, isCreatePage: true);
				ModifyManifestFileLinks(fileNode, namespaceManager);
			}
			XmlNode listItemNode = GetListItemNode(key, manifestDom, namespaceManager);
			if (listItemNode != null)
			{
				ModifyManifestListItemUrlAndName(listItemNode, key, (string)targetPageUrlMap[key], string.Empty);
				ModifyManifestVersions(listItemNode, namespaceManager, "./deployment:Versions/deployment:ListItem", specifyVersion: false);
				ModifyManifestListItemVariationsFiltering(listItemNode, listItemNode, namespaceManager, filterPageLayout: false);
				ModifyManifestListItemFieldsFiltering(listItemNode, namespaceManager, array, setValueToEmptyString: true);
				ModifyManifestListItemFieldsFiltering(listItemNode, namespaceManager, ratingsProperties);
			}
		}
	}

	private void ModifyXmlForSynchronizePage(XmlDocument manifestDom)
	{
		XmlNamespaceManager namespaceManager = GetNamespaceManager(manifestDom);
		ModifyManifestFilterObjectsOutsideWeb(manifestDom, namespaceManager, importSourceLabelServerRelativeUrl);
		ModifyManifestPageLayoutFiltering(importSourcePageLayoutUrl, manifestDom, namespaceManager);
		XmlNode fileNode = GetFileNode(importSourcePageUrl, manifestDom, namespaceManager);
		if (fileNode != null)
		{
			sourcePageNodeFound = true;
			ModifyManifestFileUrlAndName(fileNode);
			ModifyManifestVersions(fileNode, namespaceManager, "./deployment:Versions/deployment:File[@Version=\"{0}\"]");
			ModifyManifestFileVariationsFiltering(fileNode, fileNode, namespaceManager, filterPageLayout: true);
			string[] propertiesToFilter = new string[5] { "vti_title", "Comments", "PublishingStartDate", "PublishingExpirationDate", "PublishingContact" };
			ModifyManifestPropertiesFiltering(fileNode, namespaceManager, propertiesToFilter, setValueToEmptyString: false);
			string[] propertiesToFilter2 = new string[4] { "RcaSourceDocId", "RcaContentField", "RcaStylesField", "RcaTransformerId" };
			ModifyManifestPropertiesFiltering(fileNode, namespaceManager, propertiesToFilter2, setValueToEmptyString: true);
			ModifyManifestFileWebParts(fileNode, namespaceManager, isCreatePage: false);
			ModifyManifestFileLinks(fileNode, namespaceManager);
		}
		XmlNode listItemNode = GetListItemNode(importSourcePageUrl, manifestDom, namespaceManager);
		if (listItemNode != null)
		{
			sourceItemNodeFound = true;
			ModifyManifestListItemUrlAndName(listItemNode);
			ModifyManifestVersions(listItemNode, namespaceManager, "./deployment:Versions/deployment:ListItem", specifyVersion: false);
			ModifyManifestListItemVariationsFiltering(listItemNode, listItemNode, namespaceManager, filterPageLayout: true);
			string[] fieldsToFilterOut = new string[5] { "Title", "Comments", "PublishingStartDate", "PublishingExpirationDate", "PublishingContact" };
			ModifyManifestListItemFieldsFiltering(listItemNode, namespaceManager, fieldsToFilterOut, setValueToEmptyString: false);
		}
	}

	private void ModifyManifestFileUrlAndName(XmlNode fileNode)
	{
		ModifyManifestFileUrlAndName(fileNode, importSourcePageUrl, importDestPageUrl, importDestPageName);
	}

	private static void ModifyManifestFileUrlAndName(XmlNode fileNode, string oldValue, string newValue, string title)
	{
		string value = fileNode.Attributes["Url"].Value;
		fileNode.Attributes["Url"].Value = value.Replace(oldValue, newValue);
		fileNode.Attributes["Name"].Value = title;
	}

	private void ModifyManifestListItemUrlAndName(XmlNode listItemNode)
	{
		ModifyManifestListItemUrlAndName(listItemNode, importSourcePageUrl, importDestPageUrl, importDestPageName);
	}

	private static void ModifyManifestListItemUrlAndName(XmlNode listItemNode, string oldValue, string newValue, string title)
	{
		string value = listItemNode.Attributes["FileUrl"].Value;
		listItemNode.Attributes["FileUrl"].Value = value.Replace(oldValue, newValue);
		listItemNode.Attributes["Name"].Value = title;
	}

	private static void ModifyManifestVersions(XmlNode mainNode, XmlNamespaceManager nsmgr, string versionNodeSelectExprFormat)
	{
		ModifyManifestVersions(mainNode, nsmgr, versionNodeSelectExprFormat, specifyVersion: true);
	}

	private static void ModifyManifestVersions(XmlNode mainNode, XmlNamespaceManager nsmgr, string versionNodeSelectExprFormat, bool specifyVersion)
	{
		XmlAttribute xmlAttribute = mainNode.Attributes["Version"];
		XmlAttribute xmlAttribute2 = mainNode.Attributes["ModerationStatus"];
		string empty = string.Empty;
		empty = ((!specifyVersion) ? string.Format(CultureInfo.InvariantCulture, versionNodeSelectExprFormat) : string.Format(CultureInfo.InvariantCulture, versionNodeSelectExprFormat, new object[1] { xmlAttribute.Value }));
		if (xmlAttribute != null)
		{
			string value = xmlAttribute.Value;
			xmlAttribute.Value = GetNextVersionString(value);
			XmlNode versionSpecificNode = GetVersionSpecificNode(mainNode, value, nsmgr, empty);
			if (versionSpecificNode != null && specifyVersion)
			{
				versionSpecificNode.Attributes["Version"].Value = xmlAttribute.Value;
			}
			if (xmlAttribute2 == null)
			{
				return;
			}
			xmlAttribute2.Value = "Draft";
			if (versionSpecificNode != null)
			{
				XmlAttribute xmlAttribute3 = versionSpecificNode.Attributes["ModerationStatus"];
				if (xmlAttribute3 != null)
				{
					xmlAttribute3.Value = xmlAttribute2.Value;
				}
			}
			return;
		}
		ULS.SendTraceTag(947288425u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.ModifyManifestVersions() failed to get mainNode's Attributes[\"Version\"].");
		throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
	}

	private static string GetNextVersionString(string originalVersion)
	{
		string result = "1.511";
		if (string.IsNullOrEmpty(originalVersion))
		{
			return result;
		}
		if (int.TryParse(originalVersion, NumberStyles.Any, CultureInfo.InvariantCulture, out var result2))
		{
			result = Convert.ToString(checked(result2 + 1), CultureInfo.InvariantCulture) + ".1";
		}
		return result;
	}

	private void ModifyManifestListItemVariationsFiltering(XmlNode listItemMainNode, XmlNode listItemNode, XmlNamespaceManager nsmgr, bool filterPageLayout)
	{
		string xpath = "deployment:Fields";
		XmlNode xmlNode = listItemNode.SelectSingleNode(xpath, nsmgr);
		if (xmlNode != null)
		{
			string[] array = new string[3] { "PublishingVariationGroupID", "PublishingVariationRelationshipLinkFieldID", "PublishingPageLayout" };
			for (int i = 0; i < array.Length; i = checked(i + 1))
			{
				if (!("PublishingPageLayout" != array[i]) && !filterPageLayout)
				{
					continue;
				}
				xpath = string.Format(CultureInfo.InvariantCulture, "deployment:Fields/deployment:Field[@Name='{0}']", new object[1] { array[i] });
				XmlNode xmlNode2 = listItemNode.SelectSingleNode(xpath, nsmgr);
				if (xmlNode2 != null)
				{
					if ("PublishingVariationRelationshipLinkFieldID" == array[i] || "PublishingPageLayout" == array[i])
					{
						RemoveLinkNode(listItemMainNode, xmlNode2, nsmgr);
					}
					if (clearVariationFields && ("PublishingVariationRelationshipLinkFieldID" == array[i] || "PublishingVariationGroupID" == array[i]) && xmlNode2.Attributes["Value"] != null)
					{
						xmlNode2.Attributes["Value"].Value = string.Empty;
					}
				}
			}
		}
		xpath = "deployment:Versions/deployment:ListItem";
		XmlNodeList xmlNodeList = listItemNode.SelectNodes(xpath, nsmgr);
		foreach (XmlNode item in xmlNodeList)
		{
			ModifyManifestListItemVariationsFiltering(listItemMainNode, item, nsmgr, filterPageLayout);
		}
	}

	private static void ModifyManifestListItemFieldsFiltering(XmlNode listItemNode, XmlNamespaceManager nsmgr, string[] fieldsToFilterOut, bool setValueToEmptyString)
	{
		string xpath = "deployment:Fields";
		XmlNode xmlNode = listItemNode.SelectSingleNode(xpath, nsmgr);
		if (xmlNode != null)
		{
			for (int i = 0; i < fieldsToFilterOut.Length; i = checked(i + 1))
			{
				xpath = string.Format(CultureInfo.InvariantCulture, "deployment:Fields/deployment:Field[@Name='{0}']", new object[1] { fieldsToFilterOut[i] });
				XmlNode xmlNode2 = listItemNode.SelectSingleNode(xpath, nsmgr);
				if (xmlNode2 == null)
				{
					continue;
				}
				if (setValueToEmptyString)
				{
					bool flag = "_dlc_DocIdPersistId" == fieldsToFilterOut[i];
					XmlAttribute xmlAttribute = xmlNode2.Attributes["Value"];
					if (xmlAttribute != null && !flag)
					{
						xmlAttribute.Value = string.Empty;
					}
					else if (flag)
					{
						if (xmlAttribute == null)
						{
							xmlAttribute = xmlNode2.OwnerDocument.CreateAttribute("Value");
							xmlNode2.Attributes.Append(xmlAttribute);
						}
						string value = "true";
						XmlAttribute xmlAttribute2 = xmlNode2.Attributes["Type"];
						if (xmlAttribute2 != null && string.Compare(xmlAttribute2.Value, MetaInfoValueType.Integer.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
						{
							value = "1";
						}
						xmlAttribute.Value = value;
					}
				}
				else
				{
					xmlNode.RemoveChild(xmlNode2);
				}
			}
		}
		xpath = "deployment:Versions/deployment:ListItem";
		XmlNodeList xmlNodeList = listItemNode.SelectNodes(xpath, nsmgr);
		foreach (XmlNode item in xmlNodeList)
		{
			ModifyManifestListItemFieldsFiltering(item, nsmgr, fieldsToFilterOut, setValueToEmptyString);
		}
	}

	private static void ModifyManifestListItemFieldsFiltering(XmlNode listItemNode, XmlNamespaceManager nsmgr, ModifyField[] fieldsToModify)
	{
		string xpath = "deployment:Fields";
		XmlNode xmlNode = listItemNode.SelectSingleNode(xpath, nsmgr);
		if (xmlNode != null)
		{
			for (int i = 0; i < fieldsToModify.Length; i = checked(i + 1))
			{
				xpath = string.Format(CultureInfo.InvariantCulture, "deployment:Fields/deployment:Field[@FieldId='{0}']", new object[1] { fieldsToModify[i].fieldId.ToString("D") });
				XmlNode xmlNode2 = listItemNode.SelectSingleNode(xpath, nsmgr);
				if (xmlNode2 == null)
				{
					continue;
				}
				if (fieldsToModify[i].newValue != null)
				{
					XmlAttribute xmlAttribute = xmlNode2.Attributes["Value"];
					if (xmlAttribute != null)
					{
						xmlNode2.Attributes["Value"].Value = fieldsToModify[i].newValue;
					}
				}
				else
				{
					xmlNode.RemoveChild(xmlNode2);
				}
			}
		}
		xpath = "deployment:Versions/deployment:ListItem";
		XmlNodeList xmlNodeList = listItemNode.SelectNodes(xpath, nsmgr);
		foreach (XmlNode item in xmlNodeList)
		{
			ModifyManifestListItemFieldsFiltering(item, nsmgr, fieldsToModify);
		}
	}

	private void ModifyManifestFileVariationsFiltering(XmlNode fileMainNode, XmlNode fileNode, XmlNamespaceManager nsmgr, bool filterPageLayout)
	{
		string xpath = "deployment:Properties";
		XmlNode xmlNode = fileNode.SelectSingleNode(xpath, nsmgr);
		if (xmlNode != null)
		{
			string[] array = new string[3] { "PublishingVariationGroupID", "PublishingVariationRelationshipLinkFieldID", "PublishingPageLayout" };
			for (int i = 0; i < array.Length; i = checked(i + 1))
			{
				if (!("PublishingPageLayout" != array[i]) && !filterPageLayout)
				{
					continue;
				}
				xpath = string.Format(CultureInfo.InvariantCulture, "deployment:Property[@Name='{0}']", new object[1] { array[i] });
				XmlNode xmlNode2 = xmlNode.SelectSingleNode(xpath, nsmgr);
				if (xmlNode2 != null)
				{
					if ("PublishingVariationRelationshipLinkFieldID" == array[i] || "PublishingPageLayout" == array[i])
					{
						RemoveLinkNode(fileMainNode, xmlNode2, nsmgr);
					}
					if (clearVariationFields && ("PublishingVariationRelationshipLinkFieldID" == array[i] || "PublishingVariationGroupID" == array[i]) && xmlNode2.Attributes["Value"] != null)
					{
						xmlNode2.Attributes["Value"].Value = string.Empty;
					}
				}
			}
		}
		xpath = "deployment:Versions/deployment:File";
		XmlNodeList xmlNodeList = fileNode.SelectNodes(xpath, nsmgr);
		foreach (XmlNode item in xmlNodeList)
		{
			ModifyManifestFileVariationsFiltering(fileMainNode, item, nsmgr, filterPageLayout);
		}
	}

	private static void ModifyManifestPropertiesFiltering(XmlNode propertiesOwningNode, XmlNamespaceManager nsmgr, string[] propertiesToFilter, bool setValueToEmptyString)
	{
		string xpath = "deployment:Properties";
		XmlNode xmlNode = propertiesOwningNode.SelectSingleNode(xpath, nsmgr);
		if (xmlNode != null)
		{
			for (int i = 0; i < propertiesToFilter.Length; i = checked(i + 1))
			{
				xpath = string.Format(CultureInfo.InvariantCulture, "deployment:Property[@Name='{0}']", new object[1] { propertiesToFilter[i] });
				XmlNode xmlNode2 = xmlNode.SelectSingleNode(xpath, nsmgr);
				if (xmlNode2 != null)
				{
					if (setValueToEmptyString)
					{
						if (xmlNode2.Attributes["Value"] != null)
						{
							if ("_dlc_DocIdPersistId" == propertiesToFilter[i])
							{
								string value = "true";
								XmlAttribute xmlAttribute = xmlNode2.Attributes["Type"];
								if (xmlAttribute != null && string.Compare(xmlAttribute.Value, MetaInfoValueType.Integer.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
								{
									value = "1";
								}
								xmlNode2.Attributes["Value"].Value = value;
							}
							else
							{
								xmlNode2.Attributes["Value"].Value = string.Empty;
							}
						}
					}
					else
					{
						xmlNode.RemoveChild(xmlNode2);
					}
				}
				if (setValueToEmptyString && propertiesToFilter[i] == "_dlc_DocIdPersistId")
				{
					if (xmlNode2 == null)
					{
						xpath = string.Format(CultureInfo.InvariantCulture, "deployment:Property[@Name='{0}']", new object[1] { "_dlc_DocId" });
						xmlNode2 = xmlNode.SelectSingleNode(xpath, nsmgr);
					}
					if (xmlNode2 != null)
					{
						XmlNode xmlNode3 = xmlNode.OwnerDocument.CreateNode(xmlNode2.NodeType, xmlNode2.Name, xmlNode2.NamespaceURI);
						xmlNode3.Attributes.Append(xmlNode.OwnerDocument.CreateAttribute("Name"));
						xmlNode3.Attributes["Name"].Value = "_dlc_DocIdIsMove";
						xmlNode3.Attributes.Append(xmlNode.OwnerDocument.CreateAttribute("Type"));
						xmlNode3.Attributes["Type"].Value = "String";
						xmlNode3.Attributes.Append(xmlNode.OwnerDocument.CreateAttribute("Access"));
						xmlNode3.Attributes["Access"].Value = "ReadWrite";
						xmlNode3.Attributes.Append(xmlNode.OwnerDocument.CreateAttribute("Value"));
						xmlNode3.Attributes["Value"].Value = bool.TrueString;
						xmlNode.AppendChild(xmlNode3);
					}
				}
			}
		}
		xpath = "deployment:Versions/deployment:File";
		XmlNodeList xmlNodeList = propertiesOwningNode.SelectNodes(xpath, nsmgr);
		foreach (XmlNode item in xmlNodeList)
		{
			ModifyManifestPropertiesFiltering(item, nsmgr, propertiesToFilter, setValueToEmptyString);
		}
	}

	private static void ModifyManifestPropertiesFiltering(XmlNode propertiesOwningNode, XmlNamespaceManager nsmgr, ModifyField[] propertiesToModify)
	{
		string xpath = "deployment:Properties";
		XmlNode xmlNode = propertiesOwningNode.SelectSingleNode(xpath, nsmgr);
		if (xmlNode != null)
		{
			for (int i = 0; i < propertiesToModify.Length; i = checked(i + 1))
			{
				xpath = string.Format(CultureInfo.InvariantCulture, "deployment:Property[@Name='{0}']", new object[1] { propertiesToModify[i].propertyName });
				XmlNode xmlNode2 = xmlNode.SelectSingleNode(xpath, nsmgr);
				if (xmlNode2 == null)
				{
					continue;
				}
				if (propertiesToModify[i].newValue != null)
				{
					if (xmlNode2.Attributes["Value"] != null)
					{
						xmlNode2.Attributes["Value"].Value = propertiesToModify[i].newValue;
					}
				}
				else
				{
					xmlNode.RemoveChild(xmlNode2);
				}
			}
		}
		xpath = "deployment:Versions/deployment:File";
		XmlNodeList xmlNodeList = propertiesOwningNode.SelectNodes(xpath, nsmgr);
		foreach (XmlNode item in xmlNodeList)
		{
			ModifyManifestPropertiesFiltering(item, nsmgr, propertiesToModify);
		}
	}

	private static void ModifyLevelToMinor(XmlNodeList nodes)
	{
		foreach (XmlNode node in nodes)
		{
			if (node.Attributes["Level"] != null)
			{
				node.Attributes["Level"].Value = Convert.ToString(2u, CultureInfo.InvariantCulture);
			}
		}
	}

	private void ModifyManifestFileWebParts(XmlNode fileNode, XmlNamespaceManager nsmgr, bool isCreatePage)
	{
		if (isCreatePage || UpdateWebParts)
		{
			string xpath = "deployment:WebParts/deployment:WebPart";
			XmlNodeList nodes = fileNode.SelectNodes(xpath, nsmgr);
			ModifyLevelToMinor(nodes);
		}
	}

	private static void ModifyManifestFileLinks(XmlNode fileNode, XmlNamespaceManager nsmgr)
	{
		string xpath = "deployment:Links/deployment:Link";
		XmlNodeList nodes = fileNode.SelectNodes(xpath, nsmgr);
		ModifyLevelToMinor(nodes);
	}

	private void export_ProgressUpdated(object sender, SPDeploymentEventArgs e)
	{
		((ExportProgressUpdatedCallBackHandler)Events[EventProgressUpdated])?.Invoke(sender, e);
	}

	private void import_ObjectImported(object sender, SPObjectImportedEventArgs e)
	{
		((ImportCallBackEventHandler)Events[EventCallBack])?.Invoke(sender, e);
	}

	private void import_Error(object sender, SPDeploymentErrorEventArgs e)
	{
		((ImportErrorCallBackHandler)Events[EventError])?.Invoke(sender, e);
	}

	private void ModifyManifestPageLayoutFiltering(string fileUrl, XmlDocument manifestDom, XmlNamespaceManager nsmgr)
	{
		if (!string.IsNullOrEmpty(fileUrl))
		{
			XmlNode sPObjectsNode = GetSPObjectsNode(manifestDom, nsmgr);
			XmlNode fileNode = GetFileNode(fileUrl, manifestDom, nsmgr);
			if (fileNode != null)
			{
				ULS.SendTraceTag(1431395u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ModifyManifestPageLayoutFiltering: Removing file node for file '{0}'.", fileUrl);
				sPObjectsNode.RemoveChild(fileNode.ParentNode);
			}
			XmlNode listItemNode = GetListItemNode(fileUrl, manifestDom, nsmgr);
			if (listItemNode != null)
			{
				ULS.SendTraceTag(1431424u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ModifyManifestPageLayoutFiltering: Removing item node for '{0}'.", fileUrl);
				sPObjectsNode.RemoveChild(listItemNode.ParentNode);
			}
		}
	}

	private static void ModifyDependencyFiltering(string fileUrl, XmlDocument manifestDom, XmlNamespaceManager nsmgr)
	{
		if (!string.IsNullOrEmpty(fileUrl))
		{
			XmlNode sPObjectsNode = GetSPObjectsNode(manifestDom, nsmgr);
			string xpath = string.Format(CultureInfo.InvariantCulture, "//deployment:SPObjects/deployment:SPObject[@Url=\"{0}\"][@ObjectType=\"SPFile\"]", new object[1] { fileUrl });
			XmlNode xmlNode = manifestDom.SelectSingleNode(xpath, nsmgr);
			if (xmlNode != null)
			{
				ULS.SendTraceTag(1431425u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "DeploymentWrapper.ModifyDependencyFiltering: Removing node for file url '{0}'.", fileUrl);
				sPObjectsNode.RemoveChild(xmlNode);
			}
			else
			{
				ULS.SendTraceTag(959590520u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.ModifyDependencyFiltering() failed: No file nodes were found for fileUrl = {0}.", fileUrl);
			}
			xpath = string.Format(CultureInfo.InvariantCulture, "//deployment:SPObjects/deployment:SPObject[@Url=\"{0}\"][@ObjectType=\"SPListItem\"]", new object[1] { fileUrl });
			XmlNode xmlNode2 = manifestDom.SelectSingleNode(xpath, nsmgr);
			if (xmlNode2 != null)
			{
				ULS.SendTraceTag(1431426u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "DeploymentWrapper.ModifyDependencyFiltering: Removing node for item url '{0}'.", fileUrl);
				sPObjectsNode.RemoveChild(xmlNode2);
			}
			else
			{
				ULS.SendTraceTag(959590521u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.ModifyDependencyFiltering() failed: No Item Nodes were found for fileUrl = {0}.", fileUrl);
			}
		}
	}

	private void ReparentForCopyImport(SPImportObjectCollection rootObjects)
	{
		if (rootObjects == null)
		{
			return;
		}
		foreach (SPImportObject rootObject in rootObjects)
		{
			if (!rootObject.IsDependency)
			{
				string text = rootObject.TargetParentUrl;
				switch (copyDestSmtObject.Type)
				{
				case "SPWeb":
				case "Area":
					text = copyDestSmtObject.Web.ServerRelativeUrl;
					ULS.SendTraceTag(946305382u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.ReparentForCopyImport() Web {{ newTargetParentUrl = {0}. }}", text);
					break;
				case "SPFolder":
					text = copyDestSmtObject.Folder.ServerRelativeUrl;
					ULS.SendTraceTag(946305383u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.ReparentForCopyImport() Folder {{ newTargetParentUrl = {0}. }}", text);
					break;
				case "SPList":
					text = copyDestSmtObject.List.RootFolder.ServerRelativeUrl;
					ULS.SendTraceTag(946305384u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.ReparentForCopyImport() List {{ newTargetParentUrl = {0}. }}", text);
					break;
				}
				rootObject.TargetParentUrl = text;
			}
			else
			{
				importSourcePageDependencies.Add(rootObject.SourceUrl);
			}
		}
	}

	private void configureCommonExportVariation(bool enforceMajorVersion, ref SPExportSettings exportSettings)
	{
		exportSettings.SiteUrl = site.Url;
		if (enforceMajorVersion)
		{
			exportSettings.IncludeVersions = SPIncludeVersions.LastMajor;
		}
		else
		{
			exportSettings.IncludeVersions = SPIncludeVersions.CurrentVersion;
		}
		exportSettings.ExcludeDependencies = true;
		exportSettings.IncludeSecurity = SPIncludeSecurity.None;
		exportSettings.OverwriteExistingDataFile = true;
		exportSettings.AutoGenerateDataFileName = true;
		exportSettings.FileCompression = false;
		exportSettings.FileMaxSize = 1;
		exportSettings.ExportFrontEndFileStreams = false;
	}

	private void ConfigureExportVariation(SPListItem item, bool enforceMajorVersion, ref SPExportSettings exportSettings)
	{
		configureCommonExportVariation(enforceMajorVersion, ref exportSettings);
		SPExportObject sPExportObject = new SPExportObject();
		importSourceLabelServerRelativeUrl = item.ParentList.ParentWeb.ServerRelativeUrl;
		sPExportObject.Url = CommonUtilities.ConcatUrls(item.Web.ServerRelativeUrl, item.Url);
		sPExportObject.Type = SPDeploymentObjectType.ListItem;
		exportSettings.ExportObjects.Add(sPExportObject);
	}

	private void configureExportVariation(PublishingPage page, bool enforceMajorVersion, ref SPExportSettings exportSettings)
	{
		configureCommonExportVariation(enforceMajorVersion, ref exportSettings);
		SPExportObject sPExportObject = new SPExportObject();
		exportSourcePagePagesListID = page.PublishingWeb.PagesList.ID;
		VariationLabel label = page.PublishingWeb.Label;
		if (label != null)
		{
			importSourceLabelServerRelativeUrl = CommonUtilities.GetServerRelativeUrlFromFullUrl(label.TopWebUrl);
		}
		else
		{
			importSourceLabelServerRelativeUrl = page.PublishingWeb.Web.ServerRelativeUrl;
		}
		sPExportObject.Url = CommonUtilities.ConcatUrls(page.PublishingWeb.Web.ServerRelativeUrl, page.Url);
		sPExportObject.Type = SPDeploymentObjectType.ListItem;
		exportSettings.ExportObjects.Add(sPExportObject);
	}

	private void configureExportCopyOrMove(string[] sourceSmtObjectIds, ref SPExportSettings exportSettings, SPIncludeVersions versionsToInclude)
	{
		exportSettings.SiteUrl = site.Url;
		exportSettings.IncludeVersions = versionsToInclude;
		exportSettings.IncludeSecurity = SPIncludeSecurity.None;
		exportSettings.OverwriteExistingDataFile = true;
		exportSettings.AutoGenerateDataFileName = true;
		exportSettings.FileCompression = false;
		exportSettings.FileMaxSize = 1;
		foreach (string context in sourceSmtObjectIds)
		{
			ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(site, context);
			SPExportObject sPExportObject = new SPExportObject();
			sPExportObject.ExcludeChildren = false;
			switch (objectSerializer.Type)
			{
			case "SPWeb":
			case "Area":
				sPExportObject.Url = objectSerializer.Web.ServerRelativeUrl;
				sPExportObject.Type = SPDeploymentObjectType.Web;
				if (objectSerializer.Type == "Area")
				{
					objectSerializer.Area.IterateOverAllPages(delegate(PublishingPage page)
					{
						cachePageInfoForXmlFiltering(page);
					});
				}
				break;
			case "SPList":
				sPExportObject.Id = Guid.Empty;
				break;
			case "SPFolder":
				sPExportObject.Id = Guid.Empty;
				break;
			case "SPListItem":
			{
				SPList parentList = objectSerializer.ListItem.ParentList;
				string url = CommonUtilities.ConcatUrls(parentList.ParentWeb.ServerRelativeUrl, objectSerializer.ListItem.Url);
				sPExportObject.Url = url;
				sPExportObject.Type = SPDeploymentObjectType.ListItem;
				try
				{
					if (objectSerializer.ListItem == null)
					{
						break;
					}
					if (!objectSerializer.HasCheckedInVersions)
					{
						continue;
					}
					if (PublishingPage.IsPublishingPage(objectSerializer.ListItem))
					{
						PublishingPage publishingPage2 = PublishingPage.GetPublishingPage(objectSerializer.ListItem);
						cachePageInfoForXmlFiltering(publishingPage2);
					}
					if (parentList.BaseType != SPBaseType.DocumentLibrary && copyDestSmtObject != null)
					{
						string serverRelativeUrl = parentList.RootFolder.ServerRelativeUrl;
						if (copyDestSmtObject.Url.StartsWith(serverRelativeUrl, StringComparison.OrdinalIgnoreCase))
						{
							importListItemUrls.Add(objectSerializer.ListItem.Url);
						}
					}
				}
				catch (SPException)
				{
				}
				break;
			}
			case "SPFile":
				sPExportObject.Url = CommonUtilities.ConcatUrls(objectSerializer.File.ParentFolder.ParentWeb.ServerRelativeUrl, objectSerializer.File.Url);
				sPExportObject.Type = SPDeploymentObjectType.File;
				try
				{
					if (objectSerializer.File.Item != null && PublishingPage.IsPublishingPage(objectSerializer.File.Item))
					{
						if (!objectSerializer.HasCheckedInVersions)
						{
							continue;
						}
						PublishingPage publishingPage = PublishingPage.GetPublishingPage(objectSerializer.File.Item);
						cachePageInfoForXmlFiltering(publishingPage);
					}
				}
				catch (SPException)
				{
				}
				break;
			}
			sPExportObject.IncludeDescendants = SPIncludeDescendants.All;
			if (!sPExportObject.Id.Equals(Guid.Empty) || !string.IsNullOrEmpty(sPExportObject.Url))
			{
				exportSettings.ExportObjects.Add(sPExportObject);
			}
		}
	}

	private int configureExportCreateHierarchies(SPListItemCollection items, PublishingWeb parentArea, bool enforceMajorVersion, ref SPExportSettings exportSettings, List<VariationCreateUpdateError> errors)
	{
		if (items.Count == 0)
		{
			ULS.SendTraceTag(74694u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.High, "CreateHierarchies: 0 items to export..");
			return 0;
		}
		ULS.SendTraceTag(74695u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "CreateHierarchies: '{0}' items to export..", items.Count);
		bool flag = this.list.ID == parentArea.PagesListId;
		VariationLabel label = targetArea.Label;
		configureCommonExportVariation(flag && enforceMajorVersion, ref exportSettings);
		List<string> list = new List<string>();
		bool flag2 = this.list.BaseType == SPBaseType.DocumentLibrary && !MultiLingualResourceList.IsListMarkedAsCreatedByVariations(this.list);
		string firstPart = string.Empty;
		if (flag)
		{
			firstPart = targetArea.PagesList.RootFolder.ServerRelativeUrl;
		}
		foreach (SPListItem item in items)
		{
			string text = SPUtility.ConcatUrls(parentArea.Web.ServerRelativeUrl, item.Url);
			string empty = string.Empty;
			if (flag)
			{
				string secondPart = CommonUtilities.RemoveListNameFromItemUrl(item.Url);
				empty = SPUtility.ConcatUrls(firstPart, secondPart);
			}
			else
			{
				empty = SPUtility.ConcatUrls(targetArea.Web.ServerRelativeUrl, item.Url);
			}
			PublishingPage publishingPage = null;
			if (flag && item.FileSystemObjectType == SPFileSystemObjectType.File)
			{
				publishingPage = new PublishingPage(item);
			}
			else
			{
				ULS.SendTraceTag(74696u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "CreateHierarchies: Skipping '{0}' because it not a publishing page.", text);
			}
			if (publishingPage != null)
			{
				VariationCreateUpdateError variationCreateUpdateError = publishingPage.IsValidVariationSource(label, overrideStopUpdate: false, isCreateHierarchies: true, enforceMajorVersion, skipIdentityTargetConflictChecks: false, stopAutoSpawnAfterDelete: true);
				if (variationCreateUpdateError != null)
				{
					if (variationCreateUpdateError.ErrorType != VariationCreateUpdateError.Type.PageSpawnTargetPageDeletedAndStopSpawn && variationCreateUpdateError.ErrorType != VariationCreateUpdateError.Type.PageSpawnTargetPageExists)
					{
						if (variationCreateUpdateError.ErrorType == VariationCreateUpdateError.Type.PageSpawnSourcePageIsCheckedOut)
						{
							list.Add(CommonUtilities.ConvertToAbsoluteUrl(text, site));
						}
						else
						{
							errors.Add(variationCreateUpdateError);
						}
					}
					continue;
				}
				importSourcePageUrls.Add(publishingPage.Url);
				string pageLayoutFileUrl = publishingPage.PageLayoutFileUrl;
				if (!string.IsNullOrEmpty(pageLayoutFileUrl))
				{
					importSourcePageLayoutUrls.Add(pageLayoutFileUrl);
				}
				else
				{
					ULS.SendTraceTag(74697u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "CreateHierarchies: Source Page layout is null or empty");
				}
				string firstPart2 = CommonUtilities.ConcatUrls(targetArea.PagesListName, publishingPage.getFolderUrl());
				firstPart2 = CommonUtilities.ConcatUrls(firstPart2, publishingPage.Name);
				targetPageUrlMap.Add(item.Url, firstPart2);
				empty = CommonUtilities.ConcatUrls(targetArea.Web.ServerRelativeUrl, firstPart2);
			}
			else
			{
				if (item.File != null && item.File.CheckOutType != SPFile.SPCheckOutType.None)
				{
					ULS.SendTraceTag(74698u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "CreateHierarchies: Skipping file {0} because it was checked out", text);
					continue;
				}
				if (item.FileSystemObjectType == SPFileSystemObjectType.File)
				{
					object obj = item[FieldId.VariationsItemGroupId];
					Guid guid;
					if (obj == null)
					{
						guid = Guid.NewGuid();
						item[FieldId.VariationsItemGroupId] = guid;
						item.SystemUpdate();
					}
					else
					{
						guid = new Guid(obj.ToString());
					}
					if (flag2)
					{
						try
						{
							SPFile sPFile = CommonUtilities.TryGetFileFromUrl(empty, targetArea.Web);
							if (sPFile != null)
							{
								sPFile.Item[FieldId.VariationsItemGroupId] = guid;
								sPFile.Item.SystemUpdate();
								ULS.SendTraceTag(1406730u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "CreateHierarchies: hooked up file {0} to {1} because the URLs match", text, empty);
								continue;
							}
						}
						catch (Exception ex)
						{
							if (CommonUtilities.IsFatalException(ex))
							{
								throw;
							}
							ULS.SendTraceTag(1406731u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "CreateHierarchies: exception{2} when attempting to hook up {0} to {1} - not hooked up", text, empty, ex.ToString());
						}
					}
					string value = empty;
					if (empty.IndexOf(targetArea.Web.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase) == 0)
					{
						value = empty.Remove(0, targetArea.Web.ServerRelativeUrl.Length);
					}
					targetPageUrlMap.Add(item.Url, value);
				}
			}
			SPUtility.CreateParentFoldersForFile(targetList, empty, createAsListItem: false);
			targetFolderServerRelativeUrlMap.Add(text, CommonUtilities.EnsureEndsWithPathSeparator(getParentFolderUrl(empty)));
			SPExportObject sPExportObject = new SPExportObject();
			sPExportObject.ExcludeChildren = true;
			sPExportObject.Url = text;
			sPExportObject.Id = item.UniqueId;
			sPExportObject.Type = ((item.FileSystemObjectType == SPFileSystemObjectType.Folder) ? SPDeploymentObjectType.Folder : SPDeploymentObjectType.ListItem);
			sPExportObject.IncludeDescendants = SPIncludeDescendants.None;
			if (!sPExportObject.Id.Equals(Guid.Empty) || !string.IsNullOrEmpty(sPExportObject.Url))
			{
				exportSettings.ExportObjects.Add(sPExportObject);
			}
		}
		if (list.Count > 0)
		{
			VariationCreateUpdateError variationCreateUpdateError2 = new VariationCreateUpdateError(VariationCreateUpdateError.Type.ListSpawnItemsCheckedOut);
			variationCreateUpdateError2.ErrorMessage = Resources.GetString("ErrorCreateVariationItemsCheckedOut15");
			errors.Add(variationCreateUpdateError2);
			foreach (string item2 in list)
			{
				VariationCreateUpdateError variationCreateUpdateError3 = new VariationCreateUpdateError(VariationCreateUpdateError.Type.ListSpawnItemsCheckedOut);
				variationCreateUpdateError3.ErrorMessage = item2;
				errors.Add(variationCreateUpdateError3);
			}
		}
		ULS.SendTraceTag(74699u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "CreateHierarchies: Exported '{0}' items.", exportSettings.ExportObjects.Count);
		return exportSettings.ExportObjects.Count;
	}

	private void ReparentForCreateHierarchies(SPImportObjectCollection rootObjects)
	{
		foreach (SPImportObject rootObject in rootObjects)
		{
			if (rootObject.IsDependency)
			{
				ULS.SendTraceTag(74700u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "ReparentForCreateHierarchies: Found a dependency {0} in the manifest when there should be none", rootObject.SourceUrl);
				continue;
			}
			string text = targetFolderServerRelativeUrlMap[rootObject.SourceUrl] as string;
			if (!string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(74701u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "Create Hierarchies: Reparenting {0} to {1}", rootObject.SourceUrl, text);
				rootObject.TargetParentUrl = text;
			}
			else
			{
				ULS.SendTraceTag(74702u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "Create Hierarchies: Could not reparent {0}. There was no target url", rootObject.SourceUrl);
			}
		}
	}

	private void configureImportVariation(SPExportSettings exportSettings, bool isCreatePage, ref SPImportSettings importSettings)
	{
		importSettings.SiteUrl = site.Url;
		importSettings.FileLocation = exportSettings.FileLocation;
		importSettings.BaseFileName = exportSettings.BaseFileName;
		importSettings.UpdateVersions = SPUpdateVersions.Append;
		importSettings.IncludeSecurity = SPIncludeSecurity.None;
		importSettings.FileCompression = false;
		importSettings.SkipContentTypeMetaDataNameUpdate = true;
		importSettings.IgnoreWebParts = !isCreatePage && !UpdateWebParts;
		importSettings.RetainObjectIdentity = false;
	}

	private void configureImportCopyOrMove(SPExportSettings exportSettings, ref SPImportSettings importSettings)
	{
		importSettings.SiteUrl = site.Url;
		importSettings.FileLocation = exportSettings.FileLocation;
		importSettings.BaseFileName = exportSettings.BaseFileName;
		importSettings.UpdateVersions = SPUpdateVersions.Append;
		importSettings.IncludeSecurity = SPIncludeSecurity.None;
		importSettings.FileCompression = false;
		importSettings.UserInfoDateTime = SPImportUserInfoDateTimeOption.ImportAll;
		importSettings.RetainObjectIdentity = false;
	}

	private static XmlNamespaceManager GetNamespaceManager(XmlDocument manifestDom)
	{
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(manifestDom.NameTable);
		xmlNamespaceManager.AddNamespace("deployment", "urn:deployment-manifest-schema");
		return xmlNamespaceManager;
	}

	private static XmlNamespaceManager GetSystemDataNamespaceManager(XmlDocument systemdataDom)
	{
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(systemdataDom.NameTable);
		xmlNamespaceManager.AddNamespace("systemdata", "urn:deployment-systemdata-schema");
		return xmlNamespaceManager;
	}

	private static XmlNode GetSPObjectsNode(XmlDocument manifestDom, XmlNamespaceManager nsmgr)
	{
		string xpath = string.Format(CultureInfo.InvariantCulture, "//deployment:SPObjects");
		XmlNode xmlNode = manifestDom.SelectSingleNode(xpath, nsmgr);
		if (xmlNode == null)
		{
			ULS.SendTraceTag(926442857u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.GetSPObjectsNode() failed");
			throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
		}
		return xmlNode;
	}

	private static XmlNodeList GetSPObjectNodeList(XmlDocument manifestDom, XmlNamespaceManager nsmgr)
	{
		string xpath = string.Format(CultureInfo.InvariantCulture, "//deployment:SPObjects/deployment:SPObject");
		XmlNodeList xmlNodeList = manifestDom.SelectNodes(xpath, nsmgr);
		if (xmlNodeList == null)
		{
			ULS.SendTraceTag(947288426u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "DeploymentWrapper.GetSPObjectNodeList() failed");
			throw new SPException(Resources.GetString("ErrorVariationDeploymentManifestFormat"));
		}
		return xmlNodeList;
	}

	private static XmlNodeList GetListItemNodes(XmlDocument manifestDom, XmlNamespaceManager nsmgr)
	{
		string xpath = string.Format(CultureInfo.InvariantCulture, "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPListItem']/deployment:ListItem");
		XmlNodeList xmlNodeList = manifestDom.SelectNodes(xpath, nsmgr);
		if (xmlNodeList == null)
		{
			ULS.SendTraceTag(947156082u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.GetListItemNodes() did not find any <SPObject Type='SPListItem'> element.");
		}
		return xmlNodeList;
	}

	private static XmlNodeList GetNodesBasedOnParentId(string parentId, XmlDocument manifestDom, XmlNamespaceManager nsmgr)
	{
		string xpath = string.Format(CultureInfo.InvariantCulture, "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPListItem' and @ParentId='{0}']", new object[1] { parentId });
		XmlNodeList xmlNodeList = manifestDom.SelectNodes(xpath, nsmgr);
		if (xmlNodeList == null)
		{
			ULS.SendTraceTag(947156083u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.GetNodesBasedOnParentId() did not find any SPObject with ParentID: {0}", parentId);
		}
		return xmlNodeList;
	}

	private XmlNode GetListItemNode(string fileUrl, XmlDocument manifestDom, XmlNamespaceManager nsmgr)
	{
		string xpath = string.Format(CultureInfo.InvariantCulture, "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPListItem']/deployment:ListItem[@FileUrl=\"{0}\"]", new object[1] { fileUrl });
		XmlNode xmlNode = manifestDom.SelectSingleNode(xpath, nsmgr);
		if (xmlNode == null)
		{
			ULS.SendTraceTag(947156084u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.GetListItemNode() failed, importSourcePageUrl = {0}.", importSourcePageUrl);
		}
		return xmlNode;
	}

	private static XmlNodeList GetWebNodes(XmlDocument manifestDom, XmlNamespaceManager nsmgr)
	{
		string xpath = string.Format(CultureInfo.InvariantCulture, "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPWeb']/deployment:Web");
		XmlNodeList xmlNodeList = manifestDom.SelectNodes(xpath, nsmgr);
		if (xmlNodeList == null)
		{
			ULS.SendTraceTag(947156085u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.GetWebNodes() did not find any <SPObject Type='SPWeb'> element.");
		}
		return xmlNodeList;
	}

	private static XmlNodeList GetFileNodes(XmlDocument manifestDom, XmlNamespaceManager nsmgr)
	{
		string xpath = string.Format(CultureInfo.InvariantCulture, "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPFile']/deployment:File");
		XmlNodeList xmlNodeList = manifestDom.SelectNodes(xpath, nsmgr);
		if (xmlNodeList == null)
		{
			ULS.SendTraceTag(947156086u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.GetFileNodes() did not find any <SPObject Type='SPFile'> element");
		}
		return xmlNodeList;
	}

	private static XmlNode GetFileNode(string fileUrl, XmlDocument manifestDom, XmlNamespaceManager nsmgr)
	{
		string xpath = string.Format(CultureInfo.InvariantCulture, "//deployment:SPObjects/deployment:SPObject[@ObjectType='SPFile']/deployment:File[@Url=\"{0}\"]", new object[1] { fileUrl });
		XmlNode xmlNode = manifestDom.SelectSingleNode(xpath, nsmgr);
		if (xmlNode == null)
		{
			ULS.SendTraceTag(947156087u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "DeploymentWrapper.GetFileNode() failed, fileUrl = {0}.", fileUrl);
		}
		return xmlNode;
	}

	private static XmlNode GetVersionSpecificNode(XmlNode mainNode, string version, XmlNamespaceManager nsmgr, string versionSpecificNodeSelectExpr)
	{
		string text = string.Format(CultureInfo.InvariantCulture, versionSpecificNodeSelectExpr, new object[1] { version });
		text = text.Replace("'", "");
		return mainNode.SelectSingleNode(text, nsmgr);
	}

	private static void RemoveLinkNode(XmlNode linksParentNode, XmlNode nodeContainingLinkValue, XmlNamespaceManager nsmgr)
	{
		string xpath = string.Format(CultureInfo.InvariantCulture, "deployment:Links");
		XmlNode xmlNode = linksParentNode.SelectSingleNode(xpath, nsmgr);
		if (xmlNode == null || nodeContainingLinkValue.Attributes["Value"] == null)
		{
			return;
		}
		string value = nodeContainingLinkValue.Attributes["Value"].Value;
		string[] array = value.Split(',');
		if (array.Length < 1)
		{
			return;
		}
		string text = array[0].Trim();
		if (CommonUtilities.IsAbsoluteUrl(text))
		{
			text = CommonUtilities.GetServerRelativeUrlFromFullUrl(array[0].Trim());
		}
		if (!string.IsNullOrEmpty(text))
		{
			xpath = string.Format(CultureInfo.InvariantCulture, "deployment:Link[@TargetUrl=\"{0}\"]", new object[1] { text });
			XmlNode xmlNode2 = xmlNode.SelectSingleNode(xpath, nsmgr);
			if (xmlNode2 != null)
			{
				xmlNode?.RemoveChild(xmlNode2);
			}
		}
	}

	private void ModifyManifestFilterObjectsOutsideWeb(XmlDocument manifestDom, XmlNamespaceManager nsmgr, string webServerRelativeUrl)
	{
		XmlNodeList sPObjectNodeList = GetSPObjectNodeList(manifestDom, nsmgr);
		foreach (XmlNode item in sPObjectNodeList)
		{
			switch (item.Attributes["ObjectType"].Value)
			{
			case "SPFile":
			case "SPListItem":
			{
				XmlAttribute xmlAttribute2 = item.Attributes["Url"];
				if (xmlAttribute2 != null)
				{
					string value = xmlAttribute2.Value;
					if (value.StartsWith(webServerRelativeUrl, StringComparison.OrdinalIgnoreCase))
					{
						continue;
					}
				}
				break;
			}
			case "SPContentType":
			{
				XmlAttribute xmlAttribute = item.Attributes["ParentId"];
				if (xmlAttribute != null && GetGuidFromString(xmlAttribute.Value).Equals(exportSourcePagePagesListID))
				{
					continue;
				}
				break;
			}
			}
			item.ParentNode.RemoveChild(item);
		}
	}

	private static Guid GetGuidFromString(string stringValue)
	{
		try
		{
			return new Guid(stringValue);
		}
		catch (FormatException)
		{
		}
		catch (OverflowException)
		{
		}
		catch (ArgumentNullException)
		{
		}
		return Guid.Empty;
	}
}
