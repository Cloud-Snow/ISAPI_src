using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal;

internal static class VariationWorkItemHelper
{
	private const string DelimId = ":";

	private const string AppendIdFormat = "{0}:";

	internal static string SerializeVariationLabels(ReadOnlyCollection<VariationLabel> varLabels)
	{
		if (varLabels == null || varLabels.Count <= 0)
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (VariationLabel varLabel in varLabels)
		{
			Guid itemUniqueId = varLabel.ItemUniqueId;
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "{0}:", new object[1] { itemUniqueId.ToString("N", CultureInfo.InvariantCulture) });
		}
		return stringBuilder.ToString().TrimEnd(":".ToCharArray());
	}

	internal static ReadOnlyCollection<VariationLabel> DeserializeLabels(string serializedIds, CachedVariationSettings varSettings)
	{
		if (varSettings == null)
		{
			return null;
		}
		if (string.IsNullOrEmpty(serializedIds))
		{
			return varSettings.Labels;
		}
		string[] array = serializedIds.Split(":".ToCharArray());
		Collection<VariationLabel> collection = new Collection<VariationLabel>();
		string[] array2 = array;
		foreach (string key in array2)
		{
			if (varSettings.LabelDictionary.ContainsKey(key))
			{
				collection.Add(varSettings.LabelDictionary[key]);
			}
		}
		return new ReadOnlyCollection<VariationLabel>(collection);
	}

	public static SPListItem AddLabel(SPSite site, string title, string description, string language, string locale, string labelDisplayName, string hierarchyCreationMode, bool isSource, string sourceWebTemplate)
	{
		using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(site);
		SPList variationLabelsList = variationSettings.VariationLabelsList;
		SPListItem sPListItem = variationLabelsList.AddItem();
		sPListItem["Hierarchy Is Created"] = false;
		sPListItem[SPBuiltInFieldId.Title] = title;
		sPListItem["Description"] = description;
		sPListItem["Flag Control Display Name"] = labelDisplayName;
		sPListItem["Language"] = language;
		sPListItem["Locale"] = locale;
		sPListItem["Hierarchy Creation Mode"] = hierarchyCreationMode;
		sPListItem["Is Source"] = isSource;
		if (isSource)
		{
			variationSettings.SourceRootWebTemplate = sourceWebTemplate;
			variationSettings.Update();
		}
		sPListItem.Update();
		return sPListItem;
	}

	internal static void SetVariationsRoot(SPSite variationsSite, SPWeb web)
	{
		if (variationsSite == null)
		{
			throw new ArgumentNullException("variationsSite");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(variationsSite);
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		variationSettings.RootPublishingWeb = publishingWeb;
	}

	internal static void EnqueueCreateHierarchiesWorkItem(SPSite site, int lastlabelItemID)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		site.AddWorkItem(Guid.Empty, DateTime.UtcNow, CreateVariationHierarchiesJobDefinition.CreateVariationHierarchiesWorkItemGuid, site.RootWeb.ID, site.ID, -1, fSetWebId: false, Guid.Empty, Guid.Empty, site.RootWeb.CurrentUser.ID, null, lastlabelItemID.ToString(), Guid.Empty);
	}

	internal static void EnqueueCreateTargetWebWorkItem(SPSite site, SPWeb sourceWeb, VariationJobType jobType, string webTemplate, bool isCreateHierarchies, ReadOnlyCollection<VariationLabel> varLabels, CachedVariationSettings varSettings)
	{
		Guid empty = Guid.Empty;
		CommonUtilities.ConfirmNotNull(site, "site");
		CommonUtilities.ConfirmNotNull(sourceWeb, "sourceWeb");
		SpawnSitesPayLoadItem spawnSitesPayLoadItem = new SpawnSitesPayLoadItem();
		spawnSitesPayLoadItem.jobType = jobType;
		spawnSitesPayLoadItem.sourceUrl = sourceWeb.ServerRelativeUrl;
		empty = (spawnSitesPayLoadItem.groupID = InitializeWebForSpawn(sourceWeb, varSettings));
		spawnSitesPayLoadItem.webTemplate = webTemplate;
		spawnSitesPayLoadItem.targetVariationLabels = SerializeVariationLabels(varLabels);
		spawnSitesPayLoadItem.isCreateHierarchies = isCreateHierarchies;
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(SpawnSitesPayLoadItem));
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		xmlSerializer.Serialize(stringWriter, spawnSitesPayLoadItem);
		string strTextPayload = stringWriter.ToString();
		if (varLabels != null && varLabels.Count == 1)
		{
			VariationLabel variationLabel = varLabels[0];
			VariationSettings.bihConsumer.BehaveAndThrow("SpawnSitesJobDefinition_EnqueueCreateTargetWebWorkItem_BeforeRelListUpdate", new SPException());
			RelationshipListUtility.AddPendingRelationshipListEntry(site, empty, variationLabel.ItemUniqueId, RelationshipType.SPWeb, isCreateHierarchies);
		}
		else
		{
			string text = ((varLabels == null) ? "varLabels is null" : $"{varLabels.Count} varLabels were specified");
			ULS.SendTraceTag(73995u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "EnqueueCreateTargetWebWorkItem : Not adding relationship for source '{0}' because {1}", sourceWeb.Url, text);
		}
		ULS.SendTraceTag(73996u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "EnqueueCreateTargetWebWorkItem : Enqueing work item for spawning web = '{0}'", sourceWeb.Url);
		VariationSettings.bihConsumer.BehaveAndThrow("SpawnSitesJobDefinition_EnqueueCreateTargetWebWorkItem_BeforeEnqueueWorkItem", new SPException());
		site.AddWorkItem(Guid.Empty, DateTime.UtcNow, SpawnSitesJobDefinition.SpawnSitesWorkItemGuid, sourceWeb.ID, site.ID, -1, fSetWebId: false, Guid.Empty, Guid.Empty, site.RootWeb.CurrentUser.ID, null, strTextPayload, Guid.Empty);
	}

	internal static Guid InitializeWebForSpawn(SPWeb sourceWeb, CachedVariationSettings variationSettings)
	{
		Guid empty = Guid.Empty;
		if (sourceWeb == null)
		{
			ULS.SendTraceTag(73997u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.High, "InitializeWebForSpawn : Unable to get PublishingWeb since sourceWeb is null");
			throw new ArgumentNullException("sourceWeb");
		}
		if (variationSettings == null)
		{
			ULS.SendTraceTag(73998u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.High, "InitializeWebForSpawn : variationSettings is null");
			throw new ArgumentNullException("variationSettings");
		}
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(sourceWeb);
		if (string.IsNullOrEmpty(publishingWeb.VariationGroupId))
		{
			publishingWeb.IsMarkedAsInVariationSourceHierarchy = true;
			empty = publishingWeb.Web.ID;
			publishingWeb.Update();
			RelationshipListUtility.AddRelationshipListEntry(RelationshipListUtility.GetRelationshipList(sourceWeb.Site.RootWeb), empty, sourceWeb.ServerRelativeUrl, sourceWeb.ParentWeb.ServerRelativeUrl, string.Empty, RelationshipType.SPWeb, VariationCreationStatus.Completed, variationSettings.SourceLabel.ItemUniqueId);
		}
		else
		{
			empty = new Guid(publishingWeb.VariationGroupId);
		}
		return empty;
	}

	internal static bool EnqueueWorkItemsForList(SPSite elevatedSite, SPWeb elevatedSourceWeb, MultiLingualResourceList sourceList)
	{
		bool result = false;
		if (sourceList == null)
		{
			return result;
		}
		Collection<VariationLabel> collection = new Collection<VariationLabel>();
		CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(elevatedSite);
		SPListItemCollection sPListItemCollection = null;
		_ = sourceList.VariationGroupId;
		if (sourceList.VariationGroupId != Guid.Empty)
		{
			sPListItemCollection = RelationshipListUtility.GetRelationshipListEntriesWithGroupId(RelationshipListUtility.GetRelationshipList(elevatedSite.RootWeb), sourceList.VariationGroupId);
		}
		bool flag = sPListItemCollection != null && sPListItemCollection.Count > 0;
		if (cachedVariationSettings.SpawnedLabels != null && cachedVariationSettings.SpawnedLabels.Count > 1)
		{
			foreach (VariationLabel spawnedLabel in cachedVariationSettings.SpawnedLabels)
			{
				if (!spawnedLabel.IsSource && (!flag || string.IsNullOrEmpty(MultiLingualResourceList.GetVariation(sPListItemCollection, spawnedLabel))))
				{
					collection.Add(spawnedLabel);
				}
			}
			if (collection.Count > 0)
			{
				EnqueueCreateListWorkItem(elevatedSite, elevatedSourceWeb, sourceList, isCreateHierarchies: false, new ReadOnlyCollection<VariationLabel>(collection));
				result = true;
			}
		}
		return result;
	}

	internal static void EnqueueCreateListWorkItem(SPSite site, SPWeb parentWeb, MultiLingualResourceList resourceList, bool isCreateHierarchies, ReadOnlyCollection<VariationLabel> varLabels)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(site.ID);
			using SPWeb sPWeb = sPSite.OpenWeb(parentWeb.ID);
			CommonUtilities.ConfirmNotNull(site, "site");
			CommonUtilities.ConfirmNotNull(sPSite, "site");
			CommonUtilities.ConfirmNotNull(resourceList, "resourceList");
			CommonUtilities.ConfirmNotNull(sPWeb, "parentWeb");
			CommonUtilities.ConfirmNotNull(varLabels, "varLabels");
			Guid iD = sPWeb.ID;
			string rootFolderUrl = resourceList.RootFolderUrl;
			bool created;
			Guid guid = resourceList.EnsureVariationGroupId(out created);
			if (created)
			{
				RelationshipListUtility.AddRelationshipListEntry(RelationshipListUtility.GetRelationshipList(sPSite.RootWeb), guid, rootFolderUrl, sPWeb.ServerRelativeUrl, string.Empty, RelationshipType.SPList, VariationCreationStatus.Completed, Guid.Empty);
			}
			if (varLabels.Count == 1)
			{
				VariationLabel variationLabel = varLabels[0];
				RelationshipListUtility.AddPendingRelationshipListEntry(sPSite, guid, variationLabel.ItemUniqueId, RelationshipType.SPList, isCreateHierarchies);
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(parentWeb);
				PublishingWeb variation = publishingWeb.GetVariation(variationLabel);
				SPEventReceiverDefinitionCollection eventReceivers = variation.Web.EventReceivers;
				VariationsRelationshipListEventReceiver.Register(eventReceivers);
			}
			else
			{
				string text = ((varLabels == null) ? "varLabels is null" : string.Format(CultureInfo.InvariantCulture, "{0} varLabels were specified", new object[1] { varLabels.Count }));
				ULS.SendTraceTag(73999u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "EnqueueCreateListWorkItem : Not adding relationship for source list '{0}' because {1}", rootFolderUrl, text);
			}
			SpawnSitesPayLoadItem o = new SpawnSitesPayLoadItem
			{
				jobType = ((varLabels.Count == 1) ? VariationJobType.CreateList : VariationJobType.CreateNewList),
				sourceUrl = rootFolderUrl,
				groupID = guid,
				targetVariationLabels = SerializeVariationLabels(varLabels),
				isCreateHierarchies = isCreateHierarchies
			};
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(SpawnSitesPayLoadItem));
			using (StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture))
			{
				ULS.SendTraceTag(2466753u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "EnqueueCreateListWebWorkItem : Enqueing work item for list '{0}'", rootFolderUrl);
				xmlSerializer.Serialize(stringWriter, o);
				string strTextPayload = stringWriter.ToString();
				sPSite.AddWorkItem(Guid.Empty, DateTime.UtcNow, SpawnSitesJobDefinition.SpawnSitesWorkItemGuid, iD, sPSite.ID, -1, fSetWebId: false, Guid.Empty, Guid.Empty, sPSite.RootWeb.CurrentUser.ID, null, strTextPayload, Guid.Empty);
			}
			if (SPUtility.ContextCompatibilityLevel >= 15)
			{
				IVariationsLog variationsLog = VariationsLogFactory.CreateLogger(Resources.GetString("VariationsSiteAndListsLogCategory"), LongRunningOperationJob.OperationType.VariationSitePropagation, sPWeb);
				variationsLog.AddSuccess(Resources.GetFormattedString("PropagateVariationListJobSubmitted", rootFolderUrl));
				variationsLog.CloseSiteAndWeb();
			}
		});
	}

	internal static void EnqueuePropagatePageWorkItem(SPSite site, SPWeb parentWeb, int itemID, VariationJobType jobType, DateTime originalCreationTimeUTC, ReadOnlyCollection<VariationLabel> labels)
	{
		EnqueuePropagatePageWorkItem(site, parentWeb, itemID, jobType, originalCreationTimeUTC, labels, string.Empty);
	}

	internal static void EnqueuePropagatePageWorkItem(SPSite site, SPWeb parentWeb, int itemID, VariationJobType jobType, DateTime originalCreationTimeUTC, ReadOnlyCollection<VariationLabel> labels, string promotedMinorVersion)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		CommonUtilities.ConfirmNotNull(parentWeb, "parentWeb");
		PropagatePagesPayLoadItem propagatePagesPayLoadItem = new PropagatePagesPayLoadItem();
		propagatePagesPayLoadItem.timeCreatedUTC = originalCreationTimeUTC;
		propagatePagesPayLoadItem.promotedMinorVersion = promotedMinorVersion;
		propagatePagesPayLoadItem.isCreateHierarchies = false;
		propagatePagesPayLoadItem.jobType = jobType;
		propagatePagesPayLoadItem.targetVariationLabels = SerializeVariationLabels(labels);
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(PropagatePagesPayLoadItem));
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		xmlSerializer.Serialize(stringWriter, propagatePagesPayLoadItem);
		string strTextPayload = stringWriter.ToString();
		site.AddWorkItem(Guid.Empty, DateTime.Now.ToUniversalTime(), PropogateVariationPageJobDefinition.PropogateVariationPageWorkItemGuid, parentWeb.ID, site.ID, itemID, fSetWebId: false, Guid.Empty, Guid.Empty, parentWeb.CurrentUser.ID, null, strTextPayload, Guid.Empty);
	}

	internal static void EnqueueCreateSiteJobs(SPWeb web, ReadOnlyCollection<VariationLabel> labels, CachedVariationSettings cvs)
	{
		CommonUtilities.RunWithElevatedSiteAndWebEx(web.Site, web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool wasElevated)
		{
			using (new ThreadCultureScope(cvs.RootWebLocale, cvs.RootWebUICulture))
			{
				IVariationsLog variationsLog = VariationsLogFactory.CreateLogger(Resources.GetString("VariationsSiteAndListsLogCategory"), LongRunningOperationJob.OperationType.VariationCreateSite, elevatedWeb);
				foreach (VariationLabel label in labels)
				{
					List<VariationLabel> list = new List<VariationLabel> { label };
					EnqueueCreateTargetWebWorkItem(elevatedSite, elevatedWeb, VariationJobType.CreateAll, string.Empty, isCreateHierarchies: false, new ReadOnlyCollection<VariationLabel>(list), cvs);
				}
				variationsLog.AddSuccess(Resources.GetFormattedString("CreateVariationSiteJobSubmitted", web.Url));
				variationsLog.CloseSiteAndWeb();
			}
		});
	}

	internal static void EnqueueCreatePageJobs(string sourcePageUrl, int sourcePageID, ReadOnlyCollection<VariationLabel> labels)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(sourcePageUrl);
			using SPWeb sPWeb = sPSite.OpenWeb();
			CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(sPSite);
			using (new ThreadCultureScope(cachedVariationSettings.RootWebLocale, cachedVariationSettings.RootWebUICulture))
			{
				IVariationsLog variationsLog = VariationsLogFactory.CreateLogger(Resources.GetString("VariationsCreatePageBackgroundJobTitle"), LongRunningOperationJob.OperationType.VariationCreatePage, sPWeb);
				try
				{
					foreach (VariationLabel label in labels)
					{
						PropagatePagesPayLoadItem o = new PropagatePagesPayLoadItem
						{
							VariationLabel = label.Title,
							SourcePageUrl = sourcePageUrl,
							DestPageName = Path.GetFileName(sourcePageUrl),
							jobType = VariationJobType.CreateTargetPage,
							SourcePageID = sourcePageID
						};
						XmlSerializer xmlSerializer = new XmlSerializer(typeof(PropagatePagesPayLoadItem));
						using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
						xmlSerializer.Serialize(stringWriter, o);
						string strTextPayload = stringWriter.ToString();
						sPSite.AddWorkItem(Guid.Empty, DateTime.Now.ToUniversalTime(), PropogateVariationPageJobDefinition.PropogateVariationPageWorkItemGuid, sPWeb.ID, sPWeb.ParentWebId, 1, fSetWebId: false, Guid.Empty, Guid.Empty, sPWeb.CurrentUser.ID, null, strTextPayload, Guid.Empty);
					}
					variationsLog.AddSuccess(Resources.GetFormattedString("CreateVariationPageJobSubmitted", sourcePageUrl));
				}
				finally
				{
					variationsLog.CloseSiteAndWeb();
				}
			}
		});
	}

	internal static void EnqueueLabelDeleteWorkItem(SPSite site, SPWeb parentWeb, VariationLabel labelToDelete)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		CommonUtilities.ConfirmNotNull(parentWeb, "parentWeb");
		SpawnSitesPayLoadItem spawnSitesPayLoadItem = new SpawnSitesPayLoadItem();
		spawnSitesPayLoadItem.jobType = VariationJobType.DeleteLabel;
		List<VariationLabel> list = new List<VariationLabel>();
		list.Add(labelToDelete);
		spawnSitesPayLoadItem.targetVariationLabels = SerializeVariationLabels(new ReadOnlyCollection<VariationLabel>(list));
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(SpawnSitesPayLoadItem));
		using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		ULS.SendTraceTag(2466754u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "EnqueueLabelDeleteWorkItem : Enqueing work item for label deletion");
		xmlSerializer.Serialize(stringWriter, spawnSitesPayLoadItem);
		string strTextPayload = stringWriter.ToString();
		site.AddWorkItem(Guid.Empty, DateTime.UtcNow, SpawnSitesJobDefinition.SpawnSitesWorkItemGuid, parentWeb.ID, site.ID, labelToDelete.BackingItemID, fSetWebId: false, Guid.Empty, Guid.Empty, parentWeb.CurrentUser.ID, null, strTextPayload, Guid.Empty);
	}

	internal static void EnqueueWebScrubWorkItem(SPSite site, SPWeb webToScrub)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		CommonUtilities.ConfirmNotNull(webToScrub, "parentWeb");
		SpawnSitesPayLoadItem spawnSitesPayLoadItem = new SpawnSitesPayLoadItem();
		spawnSitesPayLoadItem.jobType = VariationJobType.DeleteVariationArtifactsFromWeb;
		spawnSitesPayLoadItem.sourceUrl = webToScrub.ServerRelativeUrl;
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(SpawnSitesPayLoadItem));
		using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		ULS.SendTraceTag(2466755u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "EnqueueWebScrubWorkItem : Enqueing work item for web scrubbing '{0}'", webToScrub.Url);
		xmlSerializer.Serialize(stringWriter, spawnSitesPayLoadItem);
		string strTextPayload = stringWriter.ToString();
		site.AddWorkItem(Guid.Empty, DateTime.UtcNow, SpawnSitesJobDefinition.SpawnSitesWorkItemGuid, webToScrub.ID, site.ID, 1, fSetWebId: false, Guid.Empty, Guid.Empty, webToScrub.CurrentUser.ID, null, strTextPayload, Guid.Empty);
	}
}
